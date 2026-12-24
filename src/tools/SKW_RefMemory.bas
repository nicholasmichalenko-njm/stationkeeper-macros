Attribute VB_Name = "SKW_RefMemory"
' =====================================================================
' Stationkeeper Tools: what cross-references point to, remembered and repaired (1.67.0, open item 270, RF-3;
' claude/stationkeeper-cross-references-direction.md, "References that hold, ranges, and fields by what they do").
'   SKW_RefRepair     inside Update Field Codes, before the refresh: a lost bookmark goes back on its caption or heading under its own
'                     name, so every reference to it works again; one that stretched is pulled back. Then the memory is refreshed.
' References stay Word's own: a REF field to a hidden bookmark (_Ref...). The memory only says what each bookmark stood on: a
' caption (its label) or a heading, which part of it, its words, and the section it was in. It is kept in document variables,
' which authors do not see and Metadata Clean Copy takes out. When the document has no memory of a name, the last filed draft
' supplies it (the effort data's "references", Stationkeeper 4.347.0).
' Certain means exactly one caption of that kind, or one heading, with the same words. Anything else is listed, never guessed.
' =====================================================================
Option Explicit

Private Const VAR_NAME As String = "SK References"
Private Const VAR_MAX As Long = 60000            ' Word holds 65,280 characters in one

' ---------------------------------------------------------------------
' What a reference can stand on: captions and headings, in Dictionaries
'   kind (Table, Figure..., or Heading), words, key (words to compare), number, section, start, stop (its paragraph, without its
'   mark), story, whole and r (label and number, number alone; not for a heading whose number Word counts), from (its words)
' ---------------------------------------------------------------------
Private Function Same(ByVal s As String) As String
    s = Replace(Replace(Replace(s, ChrW(8211), "-"), ChrW(8209), "-"), ChrW(8208), "-")
    s = Replace(Bare(s), ChrW(8217), "'")
    Same = LCase$(Trim$(SKW_TeRx("\s+").Replace(s, " ")))
    If Right$(Same, 1) = "." Then Same = Trim$(Left$(Same, Len(Same) - 1))
End Function

Private Function Places(ByVal d As Object, Optional ByVal look As Boolean = False) As Collection
    Dim out As New Collection, heads As Collection, all As Object, k As Variant, c As Object, i As Long, checked As Boolean
    If Not look Then                               ' look: read only, so nothing in the document changes
        For Each c In d.Content.Fields             ' a caption that moved still shows its old number
            If c.Type = wdFieldSequence Or c.Type = wdFieldStyleRef Then c.Update
        Next
    End If
    checked = (d.Revisions.Count > 0)
    Set heads = Headings(d)
    For Each c In heads
        If Not Gone(c, checked) Then out.Add c
    Next
    Set all = SKW_RgCaptions(d)
    For Each k In all.Keys
        For Each c In all(k)
            c("kind") = CStr(k)
            c("words") = c("all")
            c("start") = c("whole").Start
            c("stop") = c("whole").Paragraphs(1).Range.End - 1
            c("story") = c("whole").StoryType
            c("from") = WordsFrom(c, c("whole").Duplicate, c("all"))
            c("section") = ""
            If c("story") = wdMainTextStory Then
                For i = heads.Count To 1 Step -1
                    If heads(i)("start") < c("start") Then c("section") = heads(i)("words"): Exit For
                Next
            End If
            If Not Gone(c, checked) Then out.Add c
        Next
    Next
    For Each c In out
        c("key") = Same(c("words"))
    Next
    Set Places = out
End Function

' Every heading of the main text, in order. appendices: those on the Appendix Heading styles too.
Private Function Headings(ByVal d As Object, Optional ByVal appendices As Boolean = False) As Collection
    Dim out As New Collection, i As Long, st As Object, r As Object, p As Object, c As Object, k As Long, put1 As Boolean, seen As Object
    Set seen = CreateObject("Scripting.Dictionary")
    For i = 1 To IIf(appendices, 18, 9)
        Set st = Nothing
        On Error Resume Next
        If i > 9 Then Set st = d.Styles("Appendix Heading " & (i - 9)) Else Set st = d.Styles(-1 - i)   ' Word's own Heading i, whatever it is called here
        On Error GoTo 0
        If Not st Is Nothing Then
            For Each r In SKW_StyleRanges(d.Content, st, 5000)
                For Each p In r.Paragraphs
                    If Not seen.Exists(p.Range.Start) Then
                        seen(p.Range.Start) = True
                        Set c = HeadingAt(p)
                        c("level") = IIf(i > 9, i - 9, i)
                        If Len(c("words")) > 0 Then
                            put1 = False
                            For k = out.Count To 1 Step -1
                                If out(k)("start") < c("start") Then out.Add c, , , k: put1 = True: Exit For
                            Next
                            If Not put1 Then
                                If out.Count = 0 Then out.Add c Else out.Add c, , 1
                            End If
                        End If
                    End If
                Next
            Next
        End If
    Next
    Set Headings = out
End Function

Private Function HeadingAt(ByVal p As Object) As Object
    Dim c As Object, r As Object, w As Object, t As String, m As Object, lead As Long
    Set c = CreateObject("Scripting.Dictionary")
    t = p.Range.Text
    t = Replace(Replace(t, vbCr, ""), Chr$(7), "")
    c("kind") = "Heading"
    c("start") = p.Range.Start
    c("stop") = p.Range.End - 1
    c("story") = wdMainTextStory
    c("section") = ""
    c("number") = Trim$(p.Range.ListFormat.ListString)
    If Len(c("number")) = 0 And p.Range.Fields.Count = 0 Then
        ' a number typed in the heading, such as "Appendix A: Resumes" or "3.1 Approach"
        For Each m In SKW_TeRx("^((?:Appendix|Attachment|Annex|Section|Volume|Chapter|Part)\s+)([IVX]+|[A-Z]|\d+(?:[.\-]\d+)*)(?=[.:]|\s|$)|^()(\d+(?:\.\d+)*)(?=[.:]|\s)").Execute(t)
            c("number") = CStr(m.Value)
            lead = m.Length
            Set w = p.Range.Duplicate
            w.SetRange c("start"), c("start") + lead
            Set r = p.Range.Duplicate
            r.SetRange c("start") + Len(m.SubMatches(0)) + Len(m.SubMatches(2)), c("start") + lead
            Set c("whole") = w
            Set c("r") = r
        Next
    End If
    c("words") = SKW_TeRx("^(?:[.:]|\s)+").Replace(Mid$(t, lead + 1), "")
    c("from") = WordsFrom(c, p.Range.Duplicate, c("words"))
    Set HeadingAt = c
End Function

' Where its words start, or -1 when something in them takes places it does not show.
Private Function WordsFrom(ByVal c As Object, ByVal r As Object, ByVal words As String) As Long
    WordsFrom = c("stop") - Len(words)
    If WordsFrom < c("start") Then WordsFrom = -1: Exit Function
    r.SetRange WordsFrom, c("stop")
    If r.Text <> words Then WordsFrom = -1
End Function

' Whether a tracked deletion or move takes a place away.
Private Function Gone(ByVal c As Object, ByVal checked As Boolean) As Boolean
    Dim r As Object, x As Object
    If Not checked Then Exit Function
    Set r = ActiveDocument.Range(0, 0)
    If c.Exists("whole") Then
        Set r = c("whole")
    ElseIf c("story") = wdMainTextStory Then
        r.SetRange c("start"), c("stop")
    End If
    For Each x In r.Revisions
        If x.Type = wdRevisionDelete Or x.Type = wdRevisionMovedFrom Then
            If x.Range.Start <= r.Start And x.Range.End >= r.End Then Gone = True: Exit Function
        End If
    Next
End Function

' ---------------------------------------------------------------------
' Which part of its caption or heading a bookmark stands on
' ---------------------------------------------------------------------
' From and to of a part, or False when the place has none.
Private Function PartAt(ByVal c As Object, ByVal part As String, ByRef a As Long, ByRef b As Long) As Boolean
    a = c("start"): b = c("stop")
    Select Case part
        Case "all"
        Case "label", "number"
            If Not c.Exists("whole") Then Exit Function
            If part = "label" Then a = c("whole").Start: b = c("whole").End Else a = c("r").Start: b = c("r").End
        Case "words"
            a = c("from")
            If a < 0 Then Exit Function
        Case "after"                               ' Word's own "Only caption text" may start at the full stop
            If Not c.Exists("whole") Then Exit Function
            a = c("whole").End
        Case Else
            Exit Function
    End Select
    PartAt = (b > a)
End Function

' The part it stands on now, or "" when it is out of shape.
Private Function PartOf(ByVal c As Object, ByVal r As Object) As String
    Dim v As Variant, a As Long, b As Long
    For Each v In Array("label", "number", "all", "words", "after")
        If PartAt(c, CStr(v), a, b) Then
            If r.Start = a And (r.End = b Or (r.End = b + 1 And b = c("stop"))) Then PartOf = v: Exit Function
        End If
    Next
End Function

' The part a bookmark out of shape stood on, read from its name and the end that did not move. "" when that does not tell.
Private Function PartGuess(ByVal nm As String, ByVal c As Object, ByVal r As Object) As String
    If Not c.Exists("whole") Then Exit Function
    If LCase$(nm) Like "_ref*#n" Then
        PartGuess = "number"
    ElseIf r.Start < c("start") And r.End = c("whole").End Then
        PartGuess = "label"
    ElseIf r.Start < c("start") And (r.End = c("stop") Or r.End = c("stop") + 1) Then
        PartGuess = "all"
    End If
End Function

' ---------------------------------------------------------------------
' The memory: a line for each bookmark, name, kind, part, words, section, and how many had those words then
' ---------------------------------------------------------------------
Private Function Bare(ByVal s As String) As String
    s = Replace(SKW_TeOneLine(s), Chr$(30), "-")                          ' a footnote's mark, a picture: not words, and not for a file
    Bare = Replace(Replace(SKW_TeRx("[\x00-\x1F]").Replace(s, ""), ChrW(182), " "), ChrW(166), " ")
End Function

Private Function Line1(ByVal m As Object) As String
    Line1 = m("bookmark") & ChrW(166) & m("kind") & ChrW(166) & m("part") & ChrW(166) & Bare(m("words")) & ChrW(166) & Bare(m("section")) & ChrW(166) & m("alike")
End Function

Private Function OneMem(ByVal nm As String, ByVal kind As String, ByVal part As String, ByVal words As String, ByVal section As String, ByVal alike As Long) As Object
    Dim m As Object
    Set m = CreateObject("Scripting.Dictionary")
    m("bookmark") = nm: m("kind") = kind: m("part") = part: m("words") = words: m("section") = section: m("alike") = alike
    Set OneMem = m
End Function

Private Function VarText(ByVal d As Object, ByVal nm As String) As String
    On Error Resume Next
    VarText = d.Variables(nm).Value
End Function

Private Function Kept(ByVal d As Object, Optional ByVal base As String = VAR_NAME) As String
    Dim i As Long, s As String
    Do
        i = i + 1
        s = VarText(d, base & IIf(i > 1, " " & i, ""))
        Kept = Kept & s
    Loop While Len(s) > 0
End Function

Private Sub Keep(ByVal d As Object, ByVal s As String, Optional ByVal base As String = VAR_NAME)
    Dim i As Long, nm As String, one As String
    If s = Kept(d, base) Then Exit Sub
    Do
        i = i + 1
        nm = base & IIf(i > 1, " " & i, "")
        one = Mid$(s, (i - 1) * VAR_MAX + 1, VAR_MAX)
        If Len(one) > 0 Then
            If Len(VarText(d, nm)) > 0 Then d.Variables(nm).Value = one Else d.Variables.Add nm, one
        ElseIf Len(VarText(d, nm)) > 0 Then
            d.Variables(nm).Delete
        Else
            Exit Do
        End If
    Loop
End Sub

' name -> what the document remembers of it. Written by a later kit in another form: none.
Private Function Memory(ByVal d As Object) As Object
    Dim out As Object, v As Variant, f As Variant, i As Long
    Set out = CreateObject("Scripting.Dictionary")
    out.CompareMode = vbTextCompare
    Set Memory = out
    v = Split(Kept(d), ChrW(182))
    If UBound(v) < 1 Then Exit Function
    If v(0) <> "1" Then Exit Function
    For i = 1 To UBound(v)
        f = Split(v(i), ChrW(166))
        If UBound(f) >= 5 Then Set out(f(0)) = OneMem(f(0), f(1), f(2), f(3), f(4), CLng(Val(f(5))))
    Next
End Function

' What the last filed drafts say a name stood on, or Nothing. Two drafts that disagree say nothing.
Private Function FromDraft(ByVal nm As String) As Object
    Dim x As Object, m As Object
    For Each x In SKW_DesignRows("references")
        If StrComp(SKW_XrGet(x, "bookmark"), nm, vbTextCompare) = 0 Then
            If FromDraft Is Nothing Then
                Set FromDraft = OneMem(nm, SKW_XrGet(x, "kind"), SKW_XrGet(x, "part"), SKW_XrGet(x, "words"), SKW_XrGet(x, "section"), CLng(Val(SKW_XrGet(x, "alike"))))
            Else
                Set m = FromDraft
                If LCase$(m("kind")) <> LCase$(SKW_XrGet(x, "kind")) Or m("part") <> SKW_XrGet(x, "part") Or Same(m("words")) <> Same(SKW_XrGet(x, "words")) Then Set FromDraft = Nothing: Exit Function
            End If
        End If
    Next
End Function

' ---------------------------------------------------------------------
' The references
' ---------------------------------------------------------------------
' name -> Dictionary (name, n: how many references, links: the hyperlinks among them) of each hidden bookmark something points to.
Private Function Wanted(ByVal d As Object) As Object
    Dim out As Object, st As Object, f As Object, m As Object, x As Object
    Set out = CreateObject("Scripting.Dictionary")
    out.CompareMode = vbTextCompare
    For Each st In SKW_Stories(d)
        For Each f In st.Fields
            SKW_Pulse
            If f.Type = wdFieldRef Or f.Type = wdFieldPageRef Or f.Type = wdFieldHyperlink Then
                For Each m In SKW_TeRx("^\s*\S+\s.*?(_Ref\w+)", True).Execute(f.Code.Text)
                    If Not out.Exists(m.SubMatches(0)) Then
                        Set x = CreateObject("Scripting.Dictionary")
                        x("name") = CStr(m.SubMatches(0)): x("n") = 0
                        Set x("links") = New Collection
                        out.Add x("name"), x
                    End If
                    Set x = out(m.SubMatches(0))
                    x("n") = x("n") + 1
                    If f.Type = wdFieldHyperlink Then x("links").Add f
                Next
            End If
        Next
    Next
    Set Wanted = out
End Function

Private Function Called(ByVal c As Object) As String
    Called = Trim$(IIf(c("kind") = "Heading", "", c("kind") & " ") & c("number") & " " & SKW_Excerpt(c("words"), 70))
End Function

Private Function Quoted(ByVal s As String) As String
    Quoted = """" & SKW_Excerpt(s, 90) & """"
End Function

' How much of the words two titles share, from 0 to 1.
Private Function Near(ByVal a As String, ByVal b As String) As Double
    Dim v As Variant, has As Object, n As Long, k As Long
    Set has = CreateObject("Scripting.Dictionary")
    For Each v In Split(a, " ")
        If Len(v) > 2 Then has(v) = True
    Next
    n = has.Count
    For Each v In Split(b, " ")
        If Len(v) > 2 Then
            If has.Exists(v) Then
                If has(v) Then k = k + 1: has(v) = False
            Else
                n = n + 1
            End If
        End If
    Next
    If n > 0 Then Near = k / n
End Function

' The two places with the most of the same words, the same kind first, or "".
Private Function Closest(ByVal all As Collection, ByVal m As Object) As String
    Dim c As Object, s As Double, one As Object, two As Object, s1 As Double, s2 As Double
    For Each c In all
        s = Near(Same(m("words")), c("key"))
        If s > 0 And LCase$(c("kind")) = LCase$(m("kind")) Then s = s + 0.25
        If s > s1 Then
            Set two = one: s2 = s1
            Set one = c: s1 = s
        ElseIf s > s2 Then
            Set two = c: s2 = s
        End If
    Next
    If s1 < 0.2 Then Exit Function
    Closest = " Closest: " & Called(one)
    If s2 >= 0.2 Then Closest = Closest & "; " & Called(two)
    Closest = Closest & "."
End Function

' The one place with the same kind and words, or Nothing and why.
Private Function Match(ByVal all As Collection, ByVal m As Object, ByRef why As String) As Object
    Dim c As Object, n As Long, one As Object, names As String, what As String
    what = IIf(m("kind") = "Heading", "heading", "caption")
    why = "It pointed to the " & IIf(what = "caption", m("kind") & " ", "heading ") & Quoted(m("words"))
    If Len(Same(m("words"))) = 0 Then why = "It pointed to a " & what & " with no words, so there is nothing to find it by.": Exit Function
    For Each c In all
        If LCase$(c("kind")) = LCase$(m("kind")) And c("key") = Same(m("words")) Then
            n = n + 1
            Set one = c
            names = names & IIf(n > 1, ", ", "") & Called(c)
        End If
    Next
    If n = 0 Then
        why = why & ", which is not in this document under those words." & Closest(all, m)
    ElseIf n > 1 Then
        why = why & ". " & n & " " & what & "s have those words now: " & names & "."
    ElseIf m("alike") > 1 Then
        why = why & ". There was more than one " & what & " with those words, and " & names & " may not be the one it meant."
    Else
        why = ""
        Set Match = one
    End If
End Function

' The places a bookmark touches.
Private Function Touches(ByVal all As Collection, ByVal r As Object) As Collection
    Dim c As Object
    Set Touches = New Collection
    For Each c In all
        If c("story") = r.StoryType And r.Start < c("stop") And r.End > c("start") Then
            If c("story") = wdMainTextStory Then
                Touches.Add c
            ElseIf r.InStory(c("whole")) Then
                Touches.Add c
            End If
        End If
    Next
End Function

Private Function Alike(ByVal all As Collection, ByVal c As Object) As Long
    Dim x As Object
    For Each x In all
        If LCase$(x("kind")) = LCase$(c("kind")) And x("key") = c("key") Then Alike = Alike + 1
    Next
End Function

Private Sub PutOn(ByVal d As Object, ByVal nm As String, ByVal c As Object, ByVal a As Long, ByVal b As Long)
    Dim r As Object
    If c.Exists("whole") Then
        Set r = c("whole").Duplicate
        r.SetRange a, b
    Else
        Set r = d.Range(a, b)
    End If
    d.Bookmarks.Add nm, r
End Sub

' Puts right what references point to, and refreshes the memory. onIt: the document is on the effort's template; on any other,
' nothing is changed and lost ones are only explained. done gets (what, page, words, how) for each bookmark put right; leftOver
' gets one for each link left pointing nowhere; reasons: name -> why a lost one was left, for the list the refresh makes.
' Returns how many references are right again.
Public Function SKW_RefRepair(ByVal d As Object, ByVal onIt As Boolean, ByVal done As Collection, ByVal leftOver As Collection, ByVal reasons As Object) As Long
    Dim want As Object, all As Collection, mem As Object, k As Variant, x As Object, m As Object, c As Object, r As Object, hit As Collection
    Dim was As Boolean, why As String, part As String, a As Long, b As Long, s As String, fixed As Boolean, f As Object, i As Long, now1 As Object
    Set want = Wanted(d)
    If want.Count = 0 Then
        If onIt Then Keep d, ""
        Exit Function
    End If
    was = d.Bookmarks.ShowHidden
    On Error GoTo Fail
    d.Bookmarks.ShowHidden = True
    Set mem = Memory(d)
    Set all = Places(d)
    s = "1"
    SKW_Steps want.Count, "Reference"
    For Each k In want.Keys
        SKW_Step
        Set x = want(k)
        Set m = Nothing: Set c = Nothing: Set r = Nothing: Set now1 = Nothing
        why = "": part = "": fixed = False
        If mem.Exists(k) Then Set m = mem(k)
        If d.Bookmarks.Exists(k) Then Set r = d.Bookmarks(k).Range
        If Not r Is Nothing Then
            If r.Start = r.End Then Set r = Nothing
        End If
        If Not r Is Nothing Then
            Set hit = Touches(all, r)
            If hit.Count > 1 And Not m Is Nothing Then
                For i = hit.Count To 1 Step -1
                    If hit(i)("key") <> Same(m("words")) Or LCase$(hit(i)("kind")) <> LCase$(m("kind")) Then hit.Remove i
                Next
            End If
            If hit.Count = 1 Then
                Set c = hit(1)
                part = PartOf(c, r)
                If Len(part) = 0 And onIt Then
                    If r.Revisions.Count = 0 Then         ' while changes wait to be accepted, both numbers are in it
                        If Not m Is Nothing Then part = m("part") Else part = PartGuess(CStr(k), c, r)
                        If PartAt(c, part, a, b) Then PutOn d, CStr(k), c, a, b: fixed = True Else part = ""
                    End If
                End If
            ElseIf hit.Count = 0 And onIt And Not m Is Nothing And d.Revisions.Count = 0 Then
                Set c = Match(all, m, why)               ' it stands on something else now; moved only when that is certain
                why = ""
                If Not c Is Nothing Then
                    part = m("part")
                    If PartAt(c, part, a, b) Then PutOn d, CStr(k), c, a, b: fixed = True Else part = ""
                End If
            End If
        Else
            If m Is Nothing Then Set m = FromDraft(CStr(k))
            If Not m Is Nothing Then
                Set c = Match(all, m, why)
                If Not c Is Nothing Then
                    If Not onIt Then
                        why = "It pointed to " & Called(c) & ". Nothing was put right, because this document is not on the effort's template."
                    ElseIf PartAt(c, m("part"), a, b) Then
                        part = m("part")
                        PutOn d, CStr(k), c, a, b
                        fixed = True
                    Else
                        why = "It pointed to a part of " & Called(c) & " that is not there now."
                    End If
                End If
            End If
        End If
        If fixed Then
            SKW_RefRepair = SKW_RefRepair + x("n")
            done.Add SKW_Row("Cross-reference, put right", SKW_Page(d.Bookmarks(k).Range), Called(c), x("n") & IIf(x("n") = 1, " reference points", " references point") & " to it again")
        ElseIf r Is Nothing Then
            If Len(why) > 0 Then reasons(k) = why Else why = "What it goes to is not in this document"
            For Each f In x("links")                      ' Word shows no error in a link
                leftOver.Add SKW_Row("Link", SKW_Page(f.Result), SKW_Excerpt(f.Result.Paragraphs(1).Range.Text, 80), why)
            Next
        End If
        If Len(part) > 0 And Not c Is Nothing Then
            Set now1 = OneMem(CStr(k), c("kind"), part, c("words"), c("section"), Alike(all, c))
        ElseIf Not m Is Nothing Then
            Set now1 = m
        End If
        If Not now1 Is Nothing Then s = s & ChrW(182) & Line1(now1)
    Next
    If onIt Then Keep d, IIf(s = "1", "", s)
    d.Bookmarks.ShowHidden = was
    Exit Function
Fail:
    a = Err.Number: why = Err.Description
    On Error Resume Next
    d.Bookmarks.ShowHidden = was
    On Error GoTo 0
    Err.Raise a, , why
End Function

' ---------------------------------------------------------------------
' For the Cross-references window (1.68.0, SKW_RefList and SKW_RefRange)
' ---------------------------------------------------------------------
' Every caption and heading a reference can stand on. Changes nothing.
Public Function SKW_RfPlaces(ByVal d As Object) As Collection
    Set SKW_RfPlaces = Places(d, True)
End Function

' One part of a place (label, number, words, all) as a range, or Nothing when it has none.
Public Function SKW_RfPart(ByVal d As Object, ByVal c As Object, ByVal part As String) As Object
    Dim r As Object, a As Long, b As Long
    If Not PartAt(c, part, a, b) Then Exit Function
    If c.Exists("whole") Then Set r = c("whole").Duplicate: r.SetRange a, b Else Set r = d.Range(a, b)
    Set SKW_RfPart = r
End Function

Public Function SKW_RfPartOf(ByVal c As Object, ByVal r As Object) As String
    SKW_RfPartOf = PartOf(c, r)
End Function

Public Function SKW_RfTouches(ByVal all As Collection, ByVal r As Object) As Collection
    Set SKW_RfTouches = Touches(all, r)
End Function

Public Function SKW_RfMemory(ByVal d As Object) As Object
    Set SKW_RfMemory = Memory(d)
End Function

' What a name stood on, from the document's memory or the last filed drafts, or Nothing.
Public Function SKW_RfWas(ByVal mem As Object, ByVal nm As String) As Object
    If mem.Exists(nm) Then Set SKW_RfWas = mem(nm) Else Set SKW_RfWas = FromDraft(nm)
End Function

Public Function SKW_RfMatch(ByVal all As Collection, ByVal m As Object, ByRef why As String) As Object
    Set SKW_RfMatch = Match(all, m, why)
End Function

Public Function SKW_RfCalled(ByVal c As Object) As String
    SKW_RfCalled = Called(c)
End Function

' ---------------------------------------------------------------------
' For the sections' hidden tags (1.69.0, SKW_Sections)
' ---------------------------------------------------------------------
' Every heading, the appendices' too, in order, without those a tracked deletion or move takes away.
Public Function SKW_RfHeadings(ByVal d As Object) As Collection
    Dim c As Object, checked As Boolean
    Set SKW_RfHeadings = New Collection
    checked = (d.Revisions.Count > 0)
    For Each c In Headings(d, True)
        If Not Gone(c, checked) Then
            c("key") = Same(c("words"))
            SKW_RfHeadings.Add c
        End If
    Next
End Function

Public Function SKW_RfSame(ByVal s As String) As String
    SKW_RfSame = Same(s)
End Function

Public Function SKW_RfBare(ByVal s As String) As String
    SKW_RfBare = Bare(s)
End Function

Public Function SKW_RfKept(ByVal d As Object, ByVal base As String) As String
    SKW_RfKept = Kept(d, base)
End Function

Public Sub SKW_RfKeep(ByVal d As Object, ByVal s As String, ByVal base As String)
    Keep d, s, base
End Sub
