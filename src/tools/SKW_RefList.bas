Attribute VB_Name = "SKW_RefList"
' =====================================================================
' Stationkeeper Tools: the list in the Cross-references window (1.68.0, open item 272, XP-3;
' claude/stationkeeper-cross-references-direction.md, "The Cross-references window and page numbering").
'   SKW_RlRead        every reference in the document, with what it reads, where it points and its state:
'                     Broken (the link is lost), Old number (right place, old words), Typed (by hand, so it won't follow), OK
'   SKW_RlPoint       Point It Elsewhere: when the link was lost, every reference that shared it is put right with one choice
'   SKW_RlLink        Make It Live: a typed one becomes Word's own reference
'   SKW_RlFix         Fix the Sure Ones: lost ones whose caption or heading is certain, and old numbers. Never a typed one.
' Looking changes nothing. Each action is one Undo. A range or list whose numbers are live is one row.
' SKW_RefMemory says what a lost one pointed to; SKW_RefRange writes the references and holds the captions and headings.
' =====================================================================
Option Explicit

Private Const NUM As String = "(?:[A-Z][.\-~]?)?\d+(?:\.\d+)*(?:[\-~]\d+(?:\.\d+)*)?"
Private Const WORDS As String = "Tables?|Figures?|Figs?\.|Exhibits?|Sections?|Appendix|Appendices|Attachments?"
Private mItems As Collection
Private mMem As Object                ' what the document remembers of each bookmark
Private mOnIt As Boolean              ' the document is on the effort's template, so a lost link can be put back

Private Function Rx(ByVal pat As String, Optional ByVal ic As Boolean = True) As Object
    Set Rx = SKW_TeRx(Replace(pat, "~", ChrW(8209) & ChrW(8211)), ic)
End Function

Private Function Plain(ByVal s As String) As String
    s = Replace(Replace(Replace(s, ChrW(8209), "-"), ChrW(8211), "-"), Chr$(30), "-")
    s = Trim$(Replace(Replace(Replace(s, ChrW(160), " "), vbTab, " "), vbCr, " "))
    Do While Right$(s, 1) = "."
        s = Left$(s, Len(s) - 1)
    Loop
    Plain = LCase$(SKW_TeRx("\s+").Replace(s, " "))
End Function

' ---------------------------------------------------------------------
' Reading
' ---------------------------------------------------------------------
' Reads the open document. Returns why it could not, or "".
Public Function SKW_RlRead() As String
    Dim d As Object, codes As Boolean, was As Boolean, why As String, st As Object, all As Collection
    Set mItems = New Collection
    SKW_RlRead = SKW_RgOpen()
    If Len(SKW_RlRead) > 0 Then Exit Function
    Set d = SKW_RgDocNow()
    SKW_RlRead = SKW_Begin("Read the cross-references", False)
    If Len(SKW_RlRead) > 0 Then Exit Function
    codes = d.ActiveWindow.View.ShowFieldCodes
    was = d.Bookmarks.ShowHidden
    On Error GoTo Fail
    d.ActiveWindow.View.ShowFieldCodes = False
    d.Bookmarks.ShowHidden = True
    mOnIt = SKW_OnTemplate(d, why)
    Set mMem = SKW_RfMemory(d)
    Set all = SKW_RgPlaces()
    TrueNumbers d, all
    For Each st In SKW_Stories(d)
        If st.StoryType <> wdCommentsStory Then
            ReadLive d, st, all
            ReadTyped st, all
        End If
    Next
    InOrder
Done:
    d.Bookmarks.ShowHidden = was
    d.ActiveWindow.View.ShowFieldCodes = codes
    SKW_Finish
    Exit Function
Fail:
    SKW_RlRead = "The cross-references could not be read (" & Err.Description & ")."
    Resume PutBack
PutBack:
    On Error Resume Next
    d.Bookmarks.ShowHidden = was
    d.ActiveWindow.View.ShowFieldCodes = codes
    SKW_Finish
End Function

' The number each caption will show once Word refreshes it (now1), counted here so that looking changes nothing. Where that is
' not certain (tracked changes, a caption in a text box, a number set by hand), the number it shows is taken.
Private Sub TrueNumbers(ByVal d As Object, ByVal all As Collection)
    Dim c As Object, f As Object, m As Object, ids As Object, x As Object, heads As New Collection, h As Object, lvl As Long, chap As String, n As String, skip As Object, id As String
    Dim lastAt As Object, tail As Object
    Set ids = CreateObject("Scripting.Dictionary"): ids.CompareMode = vbTextCompare
    Set lastAt = CreateObject("Scripting.Dictionary"): lastAt.CompareMode = vbTextCompare
    Set skip = CreateObject("Scripting.Dictionary"): skip.CompareMode = vbTextCompare
    For Each c In all
        c("now1") = c("number")
        If c("kind") = "Heading" Then heads.Add c
        If c("kind") <> "Heading" And c("story") <> wdMainTextStory Then skip(c("kind")) = True
    Next
    If d.Revisions.Count > 0 Then Exit Sub
    For Each f In d.Content.Fields
        If f.Type = wdFieldSequence Then
            SKW_Pulse
            For Each m In SKW_TeRx("^\s*SEQ\s+""?([A-Za-z_]\w*)", True).Execute(f.Code.Text)
                id = CStr(m.SubMatches(0))
                If SKW_TeRx("\\[rchn]\b", True).Test(f.Code.Text) Then skip(id) = True
                lvl = 0
                For Each x In SKW_TeRx("[\\]s\D*(\d)", True).Execute(f.Code.Text)
                    lvl = CLng(x.SubMatches(0))
                Next
                If Not ids.Exists(id) Then ids(id) = 0: lastAt(id) = -1
                For Each h In heads
                    If lvl > 0 And h("level") <= lvl And h("start") > lastAt(id) And h("start") < f.Result.Start And lastAt(id) >= 0 Then ids(id) = 0
                Next
                ids(id) = ids(id) + 1
                lastAt(id) = f.Result.Start
                Set c = CaptionAt(all, f.Result.Start)
                If Not c Is Nothing And Not skip.Exists(id) Then
                    For Each tail In SKW_TeRx("^(.*?)(\d+)$").Execute(c("number"))
                        n = CStr(tail.SubMatches(0))
                        If lvl > 0 And Len(n) > 1 Then
                            chap = ""
                            For Each h In heads
                                If h("level") = ChapterLevel(c) And h("start") < c("start") Then chap = Plain(h("number"))
                            Next
                            If SKW_TeRx("^(?:\d+|[a-z])$").Test(chap) Then n = UCase$(chap) & Right$(n, 1)
                        End If
                        c("now1") = n & ids(id)
                    Next
                End If
            Next
        End If
    Next
    For Each c In all
        If skip.Exists(c("kind")) Then c("now1") = c("number")
    Next
End Sub

Private Function CaptionAt(ByVal all As Collection, ByVal at As Long) As Object
    Dim c As Object
    For Each c In all
        If c("kind") <> "Heading" Then
            If c("story") = wdMainTextStory And at >= c("start") And at <= c("whole").End Then Set CaptionAt = c: Exit Function
        End If
    Next
End Function

' The heading level a caption takes its chapter from, 0 for none.
Private Function ChapterLevel(ByVal c As Object) As Long
    Dim f As Object, m As Object
    For Each f In c("whole").Fields
        If f.Type = wdFieldStyleRef Then
            For Each m In SKW_TeRx("STYLEREF\s+""?(?:heading\s*)?(\d)", True).Execute(f.Code.Text)
                ChapterLevel = CLng(m.SubMatches(0))
            Next
        End If
    Next
End Function

' The live references of one story. Fields that read as one, such as a range or a number with its page, become one row.
Private Sub ReadLive(ByVal d As Object, ByVal st As Object, ByVal all As Collection)
    Dim f As Object, x As Object, last1 As Object, it As Object, gap As String
    SKW_Steps st.Fields.Count, "Reference"
    For Each f In st.Fields
        SKW_Step
        Set x = Atom(d, f, all)
        If Not x Is Nothing Then
            If Not last1 Is Nothing Then
                gap = ""
                If x("a") >= last1("b") And x("a") - last1("b") <= 24 Then
                    gap = Words1(st, last1("b"), x("a"))
                    If InStr(gap, vbCr) > 0 Then gap = ""
                End If
                If Len(gap) = 0 Or Not Together(it, last1, x, gap) Then Set it = Nothing
            End If
            If it Is Nothing Then
                Set it = NewItem("live", st)
                it("a") = x("a")
                it("lead") = LeadOf(st, f, x("a"), IIf(NumberOnly(x), "", "-"))
            Else
                it("reads") = it("reads") & gap
            End If
            it("atoms").Add x
            it("reads") = it("reads") & x("shown")
            it("b") = x("b")
            Set last1 = x
        End If
    Next
End Sub

Private Function NewItem(ByVal kind As String, ByVal st As Object) As Object
    Dim it As Object
    Set it = CreateObject("Scripting.Dictionary")
    it("type") = kind: it("reads") = "": it("lead") = "": it("state") = "OK": it("why") = "": it("sure") = False
    Set it("st") = st
    Set it("atoms") = New Collection
    Set it("to") = New Collection
    Set it("nums") = New Collection
    mItems.Add it
    Set NewItem = it
End Function

Private Function Words1(ByVal st As Object, ByVal a As Long, ByVal b As Long) As String
    Dim r As Object
    If b <= a Then Exit Function
    Set r = st.Duplicate
    r.SetRange a, b
    Words1 = r.Text
End Function

' The typed word a number follows, such as "Tables ", or "".
Private Function LeadOf(ByVal st As Object, ByVal f As Object, ByVal a As Long, ByVal off As String) As String
    Dim m As Object, p As Long
    If Len(off) > 0 Then Exit Function
    p = f.Result.Paragraphs(1).Range.Start
    If a - p > 24 Then p = a - 24
    For Each m In Rx("(?:^|[^A-Za-z])((?:" & WORDS & ")\s)$").Execute(Words1(st, p, a))
        LeadOf = CStr(m.SubMatches(0))
    Next
End Function

' A field that is a reference, or Nothing.
Private Function Atom(ByVal d As Object, ByVal f As Object, ByVal all As Collection) As Object
    Dim x As Object, nm As String, m As Object
    Select Case f.Type
        Case wdFieldRef, wdFieldPageRef, wdFieldNoteRef: nm = SKW_FieldBookmark(f)
        Case wdFieldHyperlink
            For Each m In SKW_TeRx("\\l\s+""?(_Ref\w+)", True).Execute(f.Code.Text)
                nm = CStr(m.SubMatches(0))
            Next
        Case Else: Exit Function
    End Select
    If Len(nm) = 0 Or LCase$(Left$(nm, 4)) = "_toc" Or Left$(nm, 1) = "\" Then Exit Function
    If d.Revisions.Count > 0 Then
        If SKW_XrDeleted(f.Result) Then Exit Function
    End If
    Set x = CreateObject("Scripting.Dictionary")
    Set x("f") = f
    x("name") = nm
    x("type") = f.Type
    x("code") = f.Code.Text
    x("shown") = f.Result.Text
    x("a") = f.Code.Start - 1
    x("b") = f.Result.End + 1
    x("counted") = SKW_TeRx("\\[wnr]\b", True).Test(x("code"))
    Judge d, x, all
    Set Atom = x
End Function

Private Function NumberOnly(ByVal x As Object) As Boolean
    If x("type") <> wdFieldRef Then Exit Function
    If InStr(1, x("shown"), "Error!", vbTextCompare) > 0 Then
        NumberOnly = x("counted") Or LCase$(x("name")) Like "_ref*#n"
    Else
        NumberOnly = Rx("^(?:" & NUM & "|[IVX]+|[A-Z])\.?$").Test(Trim$(x("shown")))
    End If
End Function

' Whether x reads as one with the reference before it.
Private Function Together(ByVal it As Object, ByVal last1 As Object, ByVal x As Object, ByVal gap As String) As Boolean
    Dim g As String
    g = LCase$(Replace(gap, ChrW(160), " "))
    If g = " on page " Or g = ", " Or g = " " Or g = ", page " Then
        If LCase$(last1("name")) = LCase$(x("name")) Then Together = True: Exit Function
        If last1.Exists("at") And x.Exists("at") Then
            If last1("at") Is x("at") Then Together = True: Exit Function
        End If
    End If
    If Not (it("lead") Like "*s?" Or it("lead") Like "*s") Then Exit Function         ' Tables, Appendices
    If Not (NumberOnly(last1) And NumberOnly(x)) Then Exit Function
    Together = Rx("^(?:\s?,\s?(?:(?:and|or)\s)?|\s[a-z]+(?:\s[a-z]+)?\s|\s?[\-~" & ChrW(8212) & ChrW(8594) & "/:+>]{1,3}\s?)$").Test(gap)
End Function

' A reference's state, and the place it points to.
Private Sub Judge(ByVal d As Object, ByVal x As Object, ByVal all As Collection)
    Dim r As Object, hit As Collection, c As Object, m As Object, why As String, want As String, shown As String, part As String
    x("state") = "OK": x("why") = "Points where it should.": x("sure") = False: x("part") = ""
    If d.Bookmarks.Exists(x("name")) Then Set r = d.Bookmarks(x("name")).Range
    If Not r Is Nothing Then
        If r.Start = r.End Then Set r = Nothing
    End If
    Set m = SKW_RfWas(mMem, x("name"))
    If Not m Is Nothing Then x("part") = m("part"): x("kind") = m("kind")
    If Not r Is Nothing Then
        Set hit = SKW_RfTouches(all, r)
        If hit.Count = 0 And Not m Is Nothing And d.Revisions.Count = 0 Then
            Lost x, m, all, "Its link is on other words now."
            Exit Sub
        End If
        If hit.Count <> 1 Then
            x("words") = SKW_Excerpt(r.Paragraphs(1).Range.Text, 80)
            x("page") = SKW_Page(r)
            If hit.Count > 1 And LCase$(Left$(x("name"), 4)) = "_ref" Then x("state") = "Old number": x("why") = "What it points to has grown over other words. Fix the Sure Ones pulls it back when it can tell to what.": x("sure") = mOnIt And Not m Is Nothing
            Exit Sub
        End If
        Set c = hit(1)
        Set x("at") = c
        x("kind") = c("kind")
        part = SKW_RfPartOf(c, r)
        If Len(part) > 0 Then x("part") = part
        shown = Plain(x("shown"))
        If x("type") = wdFieldPageRef Then
            want = Plain(SKW_Page(r))
            If want Like "*[!0-9]*" Or shown Like "*[!0-9]*" Then want = shown
        ElseIf x("type") = wdFieldRef Then
            If x("counted") Then want = Plain(c("number")) Else want = Plain(r.Text)
            If Not x("counted") And c("now1") <> c("number") Then want = Replace(want, Plain(c("number")), Plain(c("now1")), 1, 1)
            If x("counted") And Not want Like "#*" And Len(shown) > 0 Then
                If Right$(want, Len(shown)) = shown Or Right$(shown, Len(want)) = want Then want = shown
            End If
            If InStr(1, x("code"), "\r", vbTextCompare) > 0 And Len(shown) > 0 And Right$(want, Len(shown)) = shown Then want = shown
        Else
            want = shown
        End If
        If InStr(1, shown, "error!") > 0 Or shown <> want Then
            x("state") = "Old number": x("sure") = True
            x("why") = "It points to the right place, but shows " & IIf(InStr(1, shown, "error!") > 0, "an error", "an old number") & "."
        End If
        Exit Sub
    End If
    If m Is Nothing Then
        x("state") = "Broken"
        x("why") = "The link is lost, and nothing here says what it pointed to. Point it to the right one."
    Else
        Lost x, m, all, "The link is lost."
    End If
End Sub

Private Sub Lost(ByVal x As Object, ByVal m As Object, ByVal all As Collection, ByVal first1 As String)
    Dim c As Object, why As String
    x("state") = "Broken"
    Set c = SKW_RfMatch(all, m, why)
    If c Is Nothing Then
        x("why") = first1 & " " & why & " Point it to the right one."
    ElseIf mOnIt Then
        x("sure") = True
        x("why") = first1 & " It pointed to " & SKW_RfCalled(c) & ", which is still here. Fix the Sure Ones puts it back."
    Else
        x("why") = first1 & " It pointed to " & SKW_RfCalled(c) & ". Point it there again."
    End If
End Sub

' ---------------------------------------------------------------------
' Typed ones
' ---------------------------------------------------------------------
Private Sub ReadTyped(ByVal st As Object, ByVal all As Collection)
    Dim p As Object, t As String, m As Object, quick As Object, full As Object, c As Object, names As String, seen As Object, sty As String, r As Object
    Set seen = CreateObject("Scripting.Dictionary")
    names = WORDS
    For Each c In all
        If c("kind") <> "Heading" Then
            If Not seen.Exists(LCase$(c("kind"))) And Not Rx("^(?:" & WORDS & ")$").Test(c("kind")) Then seen(LCase$(c("kind"))) = True: names = names & "|" & c("kind") & "s?"
        End If
    Next
    seen.RemoveAll
    For Each c In all                                ' its own caption or heading is not a reference
        If c("story") = st.StoryType And c("story") = wdMainTextStory Then seen(c("start")) = True
    Next
    names = Cased(names)
    Set quick = Rx("\b(?:" & names & ")\s+[A-Z\d]", False)
    Set full = Rx("\b(" & names & ")(\s+)(" & NUM & "|[A-Z](?![A-Za-z\d]))((?:" & Sep() & "(?:" & NUM & "|[A-Z](?![A-Za-z\d'])))*)", False)
    For Each p In st.Paragraphs
        SKW_Pulse
        If quick.Test(p.Range.Text) And Not seen.Exists(p.Range.Start) Then
            sty = LCase$(SKW_ParaStyleName(p.Range))
            If Not (sty Like "toc*" Or sty = "table of figures" Or sty = "caption") Then
                t = ""
                Set r = SKW_RgFind(p.Range, "", 1, t)
                For Each m In full.Execute(t)
                    If Not (m.FirstIndex = 0 And Mid$(t, m.Length + 1, 1) Like "[.:" & vbTab & "]" And Len(t) > m.Length + 2) Then OneTyped st, p.Range, t, m, all
                Next
            End If
        End If
    Next
End Sub

' The words with a capital or without, for a pattern that minds case: "table 2-1" is a reference, "table a motion" is not.
Private Function Cased(ByVal names As String) As String
    Dim v As Variant
    For Each v In Split(names, "|")
        Cased = Cased & IIf(Len(Cased) > 0, "|", "") & "[" & UCase$(Left$(v, 1)) & LCase$(Left$(v, 1)) & "]" & Mid$(v, 2)
    Next
End Function

' What stands between the numbers of a list or a range.
Private Function Sep() As String
    Dim w As String
    w = Trim$(SKW_RgJoin())
    If w Like "[A-Za-z]*" And LCase$(w) <> "through" And LCase$(w) <> "to" Then w = "|" & w Else w = ""
    Sep = "(?:\s*,\s*(?:(?:and|or)\s+)?|\s+(?:and|or|through|thru|to" & w & ")\s+|\s*[~" & ChrW(8212) & "]\s*|\s+-\s+)"
End Function

Private Sub OneTyped(ByVal st As Object, ByVal pr As Object, ByVal t As String, ByVal m As Object, ByVal all As Collection)
    Dim word1 As String, nums As New Collection, seps As New Collection, x As Object, c As Object, it As Object, typed As String, r As Object, k As Long, live As Long, f As Object
    Dim after As String, before As String, sect As Boolean, j As Long, pos As Long, ends As Long
    word1 = CStr(m.SubMatches(0))
    before = Left$(t, m.FirstIndex)
    ends = Len(word1) + Len(m.SubMatches(1)) + Len(m.SubMatches(2))
    sect = (LCase$(word1) Like "section*" Or LCase$(word1) Like "app*" Or LCase$(word1) Like "att*")
    Set c = PlaceFor(all, word1, CStr(m.SubMatches(2)))
    seps.Add "": nums.Add c
    If LCase$(Right$(word1, 1)) = "s" Or LCase$(word1) = "figs." Then
        For Each x In Rx("(" & Sep() & ")(" & NUM & "|[A-Z](?![A-Za-z\d]))").Execute(CStr(m.SubMatches(3)))
            If c Is Nothing Then Exit For
            Set c = PlaceFor(all, word1, CStr(x.SubMatches(1)))
            If c Is Nothing Then Exit For             ' "Tables 2-1 and 2 crews"
            seps.Add CStr(x.SubMatches(0)): nums.Add c
            ends = ends + x.Length
        Next
    End If
    typed = Mid$(t, m.FirstIndex + 1, ends)
    after = Mid$(t, m.FirstIndex + 1 + ends)
    If nums(1) Is Nothing Then
        If Not CStr(m.SubMatches(2)) Like "*#*" Then Exit Sub                         ' "Table I showed"
        If SKW_TeRx("^\s+(?:of|in)\b", True).Test(after) Then Exit Sub                ' another document's
        If sect Then
            If Not OursGone(all, word1, CStr(m.SubMatches(2)), before) Then Exit Sub
        End If
    ElseIf sect Then
        If SKW_TeRx("^\s+(?:of|in)\s", True).Test(after) Or SKW_TeRx("[A-Z]{2,}\s+$").Test(before) Then Exit Sub
    End If
    If SKW_TeRx("^\d").Test(after) Then Exit Sub
    Set r = SKW_RgFind(pr, typed, m.FirstIndex + 1)
    If r Is Nothing Then Exit Sub
    For Each f In r.Fields
        If f.Type = wdFieldRef Then live = live + 1
        If f.Type = wdFieldSequence Or f.Type = wdFieldPageRef Then Exit Sub
    Next
    If live >= nums.Count Then Exit Sub
    If live > 0 Then                                  ' part of it is live: this row stands for all of it
        For j = mItems.Count To 1 Step -1
            If mItems(j)("type") = "live" Then
                If mItems(j)("st") Is st And mItems(j)("a") >= r.Start And mItems(j)("b") <= r.End Then mItems.Remove j
            End If
        Next
    End If
    Set it = NewItem("typed", st)
    it("a") = r.Start: it("b") = r.End
    Set it("r") = r
    it("state") = "Typed"
    it("reads") = typed
    it("word") = word1
    Set it("seps") = seps
    Set it("nums") = nums
    If nums(1) Is Nothing Then
        it("why") = "Typed by hand, and no " & IIf(sect, "section", "caption") & " here has that number. Point it to the right one."
    Else
        For k = 1 To nums.Count
            it("to").Add nums(k)
        Next
        it("why") = IIf(live > 0, "Only part of it is live, so the rest", "Typed by hand, so it") & " will not follow when numbers change."
    End If
End Sub

' 1.71.0 (E28): "See section 3.2" where this document has a section 3 and no 3.2. Without the words that send a reader on, or
' with no such chapter here, the number can be the customer's own, so nothing is said.
Private Function OursGone(ByVal all As Collection, ByVal word1 As String, ByVal n As String, ByVal before As String) As Boolean
    Dim c As Object, m As Object, chap As String
    If Not LCase$(word1) Like "section*" Then Exit Function
    If Not SKW_TeRx("\b(?:see|refer to|(?:described|shown|given|covered|discussed|addressed|detailed|provided|listed) in)\s+$", True).Test(before) Then Exit Function
    For Each m In SKW_TeRx("^(\d{1,2})\.\d").Execute(n)
        chap = CStr(m.SubMatches(0))
    Next
    If Len(chap) = 0 Then Exit Function
    For Each c In all
        If c("kind") = "Heading" Then
            If Plain(c("number")) = chap Then OursGone = True: Exit Function
        End If
    Next
End Function

' The place a typed word and number name, or Nothing.
Private Function PlaceFor(ByVal all As Collection, ByVal word1 As String, ByVal n As String) As Object
    Dim c As Object, w As String, have As String
    w = LCase$(word1)
    If w Like "fig*" Then w = "figure"
    If w = "appendices" Then w = "appendix"
    If Right$(w, 1) = "s" Then w = Left$(w, Len(w) - 1)
    n = Plain(n)
    For Each c In all
        have = Plain(c("number"))
        If c("kind") = "Heading" Then
            If w = "section" And have = n And have Like "#*" Then Set PlaceFor = c: Exit Function
            If w <> "section" And have = w & " " & n Then Set PlaceFor = c: Exit Function
        ElseIf LCase$(c("kind")) = w And have = n Then
            Set PlaceFor = c: Exit Function
        End If
    Next
End Function

' ---------------------------------------------------------------------
' The rows
' ---------------------------------------------------------------------
Private Sub InOrder()
    Dim out As New Collection, it As Object, x As Object, i As Long, rank As Variant, r As Object
    For Each it In mItems
        For Each x In it("atoms")
            If x("state") = "Broken" Or (x("state") <> "OK" And it("state") = "OK") Then it("state") = x("state"): it("why") = x("why")
            If x("sure") Then it("sure") = True
            If x.Exists("at") Then
                If it("to").Count = 0 Then
                    it("to").Add x("at")
                ElseIf Not it("to")(it("to").Count) Is x("at") Then
                    it("to").Add x("at")
                End If
            End If
        Next
        If it("type") = "live" Then
            it("why") = IIf(it("state") = "OK", "Points where it should.", it("why"))
            If Len(it("lead")) > 0 Then it("reads") = it("lead") & it("reads"): it("a") = it("a") - Len(it("lead"))
            Set r = it("st").Duplicate
            r.SetRange it("a"), it("b")
            Set it("r") = r
        End If
    Next
    For Each rank In Array("Broken", "Old number|Typed", "OK")
        For i = 1 To mItems.Count                     ' the main text comes first, each story in its own order
            If InStr("|" & rank & "|", "|" & mItems(i)("state") & "|") > 0 Then AddInPlace out, mItems(i), CStr(rank)
        Next
    Next
    Set mItems = out
End Sub

Private Sub AddInPlace(ByVal out As Collection, ByVal it As Object, ByVal rank As String)
    Dim k As Long
    For k = 1 To out.Count
        If InStr("|" & rank & "|", "|" & out(k)("state") & "|") > 0 Then
            If out(k)("st") Is it("st") And out(k)("a") > it("a") Then out.Add it, , k: Exit Sub
        End If
    Next
    out.Add it
End Sub

' How many there are, or with look only those to look at.
Public Function SKW_RlCount(ByVal look As Boolean) As Long
    Dim it As Object
    For Each it In mItems
        If Not look Or it("state") <> "OK" Then SKW_RlCount = SKW_RlCount + 1
    Next
End Function

' A line each: its number, state, what it reads, where it points, with a tab between.
Public Function SKW_RlRows(ByVal look As Boolean) As String
    Dim i As Long, it As Object
    For i = 1 To mItems.Count
        Set it = mItems(i)
        If Not look Or it("state") <> "OK" Then
            SKW_RlRows = SKW_RlRows & IIf(Len(SKW_RlRows) > 0, vbCr, "") & i & vbTab & it("state") & vbTab & SKW_Excerpt(it("reads"), 60) & vbTab & PointsTo(it)
        End If
    Next
End Function

Private Function PointsTo(ByVal it As Object) As String
    Dim n As Long
    n = it("to").Count
    If n = 1 Then
        PointsTo = SKW_RfCalled(it("to")(1))
    ElseIf n > 1 Then
        PointsTo = SKW_RfCalled(it("to")(1)) & " and " & IIf(n = 2, SKW_RfCalled(it("to")(2)), n - 1 & " more")
    ElseIf it("state") = "Broken" Or it("state") = "Typed" Then
        PointsTo = "Points nowhere"
    ElseIf it("atoms")(1).Exists("words") Then
        PointsTo = it("atoms")(1)("words")
    End If
End Function

' what: sentence, target, why.
Public Function SKW_RlTell(ByVal i As Long, ByVal what As String) As String
    Dim it As Object, p As Object, c As Object, a As String, b As String, k As Long
    If i < 1 Or i > mItems.Count Then Exit Function
    Set it = mItems(i)
    Select Case what
        Case "sentence"
            Set p = it("r").Paragraphs(1).Range
            a = Words1(it("st"), p.Start, it("r").Start)
            b = Words1(it("st"), it("r").End, p.End)
            If Len(a) > 90 Then a = "..." & Right$(a, 90)
            SKW_RlTell = SKW_Excerpt(a, 100) & IIf(Right$(a, 1) = " ", " ", "") & "[" & it("reads") & "]" & IIf(Left$(b, 1) = " ", " ", "") & SKW_Excerpt(b, 90)
            SKW_RlTell = SKW_RlTell & vbCr & IIf(it("st").StoryType = wdMainTextStory, "Page " & SKW_Page(it("r")), SKW_StoryName(it("st").StoryType))
        Case "target"
            For Each c In it("to")
                k = k + 1
                If k <= 3 Then SKW_RlTell = SKW_RlTell & IIf(k > 1, vbCr, "") & SKW_RfCalled(c) & vbCr & "     " & IIf(c("kind") = "Heading", "Heading", "Caption") & ", page " & SKW_RgPageOf(c)
            Next
            If k > 3 Then SKW_RlTell = SKW_RlTell & vbCr & "and " & (k - 3) & " more"
            If k = 0 Then
                SKW_RlTell = PointsTo(it)
                If SKW_RlTell <> "Points nowhere" And it("atoms").Count > 0 Then SKW_RlTell = SKW_RlTell & vbCr & "     Text, page " & it("atoms")(1)("page")
            End If
        Case "why": SKW_RlTell = it("why")
    End Select
End Function

' What can be done with a row: "link" (Make It Live), "point" (Point It Elsewhere), or "" (a range that is right).
Public Function SKW_RlCan(ByVal i As Long) As String
    Dim it As Object
    If i < 1 Or i > mItems.Count Then Exit Function
    Set it = mItems(i)
    If it("type") = "typed" Then
        SKW_RlCan = IIf(it("to").Count > 0, "link", "point")
    ElseIf Not LostOne(it) Is Nothing Or OnePlace(it) Then
        SKW_RlCan = "point"
    End If
End Function

Public Function SKW_RlSure() As Boolean
    Dim it As Object
    For Each it In mItems
        If it("sure") Then SKW_RlSure = True: Exit Function
    Next
End Function

' The first lost one of a row, or Nothing.
Private Function LostOne(ByVal it As Object) As Object
    Dim x As Object
    For Each x In it("atoms")
        If x("state") = "Broken" Then Set LostOne = x: Exit Function
    Next
End Function

Private Function OnePlace(ByVal it As Object) As Boolean
    Dim x As Object, one As Object, same1 As Boolean
    For Each x In it("atoms")
        If one Is Nothing Then
            Set one = x
        ElseIf LCase$(x("name")) <> LCase$(one("name")) Then
            same1 = False
            If x.Exists("at") And one.Exists("at") Then same1 = (x("at") Is one("at"))
            If Not same1 Then Exit Function
        End If
    Next
    OnePlace = True
End Function

' Goes to a reference in the document.
Public Function SKW_RlShow(ByVal i As Long) As String
    If i < 1 Or i > mItems.Count Then Exit Function
    If Not SKW_RgStillOpen(SKW_RgDocNow()) Then SKW_RlShow = "The document this window was opened for is closed. Close this window and open it again.": Exit Function
    On Error Resume Next
    mItems(i)("r").Select
    SKW_RgDocNow().ActiveWindow.ScrollIntoView mItems(i)("r")
    SKW_RlShow = "Shown in the document."
End Function

' ---------------------------------------------------------------------
' The three actions. Each reads the document again when it is done.
' ---------------------------------------------------------------------
' What a row was, to see that the document still holds it before anything changes.
Private Function Mark1(ByVal i As Long) As String
    If i < 1 Or i > mItems.Count Then Exit Function
    Mark1 = mItems(i)("a") & "|" & mItems(i)("reads") & "|" & mItems(i)("state")
End Function

Private Function Again(ByVal i As Long) As String
    Dim was As String
    was = Mark1(i)
    If Not SKW_RgStillOpen(SKW_RgDocNow()) Then Again = "The document this window was opened for is closed. Close this window and open it again.": Exit Function
    Again = SKW_RlRead()
    If Len(Again) = 0 And i > 0 And Mark1(i) <> was Then Again = "The document changed since it was read, so the list was read again. Nothing was changed. Pick it again."
End Function

' what: point, link or fix. Runs it as one Undo; a stop puts the document back.
Private Function Act(ByVal title As String, ByVal what As String, ByVal i As Long, ByVal pick As Long) As String
    Dim d As Object, was As Boolean, codes As Boolean, track As Boolean, bad As String, said As String
    Act = Again(i)
    If Len(Act) > 0 Then Exit Function
    Set d = SKW_RgDocNow()
    Act = SKW_Begin(title, True)
    If Len(Act) > 0 Then Exit Function
    was = d.Bookmarks.ShowHidden
    codes = d.ActiveWindow.View.ShowFieldCodes
    track = d.TrackRevisions
    SKW_UndoMark d
    On Error GoTo Fail
    d.ActiveWindow.View.ShowFieldCodes = False
    d.Bookmarks.ShowHidden = True
    Select Case what
        Case "point": said = PointNow(d, mItems(i), SKW_RgPlaces()(pick), bad)
        Case "link": said = LinkNow(d, mItems(i), bad)
        Case "fix": d.TrackRevisions = False: said = FixNow(d)      ' a refreshed number is not an edit
    End Select
    If Len(bad) > 0 Then Err.Raise vbObjectError + 513, , bad
    d.TrackRevisions = track
    d.Bookmarks.ShowHidden = was
    d.ActiveWindow.View.ShowFieldCodes = codes
    SKW_Finish
    Act = SKW_RlRead()
    If Len(Act) = 0 Then Act = said
    Exit Function
Fail:
    bad = Err.Description
    Resume PutBack
PutBack:
    On Error Resume Next
    d.TrackRevisions = track
    d.Bookmarks.ShowHidden = was
    d.ActiveWindow.View.ShowFieldCodes = codes
    SKW_Finish
    SKW_PutBack d
    On Error GoTo 0
    SKW_RlRead
    Act = "Word could not do it (" & bad & "). Nothing was changed."
End Function

' pick: a place's number in the list SKW_RgRows gives.
Public Function SKW_RlPoint(ByVal i As Long, ByVal pick As Long) As String
    Dim was As String
    If pick < 1 Or pick > SKW_RgPlaces().Count Then SKW_RlPoint = "Pick what it should point to.": Exit Function
    was = SKW_RfCalled(SKW_RgPlaces()(pick))
    SKW_RlPoint = Again(i)
    If Len(SKW_RlPoint) > 0 Then Exit Function
    If SKW_RlCan(i) <> "point" Then SKW_RlPoint = "A range or a list can't point to one place.": Exit Function
    If pick > SKW_RgPlaces().Count Then SKW_RlPoint = "The captions changed since they were listed. Pick again.": Exit Function
    If SKW_RfCalled(SKW_RgPlaces()(pick)) <> was Then SKW_RlPoint = "The captions changed since they were listed. Pick again.": Exit Function
    SKW_RlPoint = Act("Point it elsewhere", "point", i, pick)
End Function

Public Function SKW_RlLink(ByVal i As Long) As String
    SKW_RlLink = Act("Make it live", "link", i, 0)
End Function

Public Function SKW_RlFix() As String
    SKW_RlFix = Act("Fix the sure ones", "fix", 0, 0)
End Function

Private Function Points(ByVal n As Long) As String
    Points = IIf(n = 1, "1 reference now points to ", n & " references now point to ")
End Function

Private Function PointNow(ByVal d As Object, ByVal it As Object, ByVal c As Object, ByRef bad As String) As String
    Dim x As Object, y As Object, o As Object, n As Long, nm As String, part As String, k As Long, names As Object, v As Variant, all As New Collection
    If it("type") = "typed" Then
        PointNow = ""
        bad = Rewrite(d, it("r"), c, "label", False)
        PointNow = Points(1) & SKW_RfCalled(c) & ". It is live now. One Ctrl+Z takes it back."
        Exit Function
    End If
    Set names = CreateObject("Scripting.Dictionary"): names.CompareMode = vbTextCompare
    Set x = LostOne(it)
    For Each y In it("atoms")
        If x Is Nothing Or it("atoms").Count = 1 Then
            names(y("name")) = True
        ElseIf y("state") = "Broken" And (y("name") = x("name") Or OnePlace(it)) Then
            names(y("name")) = True
        End If
    Next
    If x Is Nothing Then
        ' its link is there: this reference alone moves, and any other to the old place stays
        If Fits(it, c) Then
            For Each y In it("atoms")
                nm = SKW_RgMark(d, c, PartFor(y, c))
                y("f").Code.Text = Replace(y("f").Code.Text, y("name"), nm, 1, 1, vbTextCompare)
                y("f").Update
            Next
        Else
            bad = RewriteItem(d, it, c)
        End If
        PointNow = Points(1) & SKW_RfCalled(c) & ". One Ctrl+Z takes it back."
        Exit Function
    End If
    ' its link was lost: every reference that shared it is put right
    For k = mItems.Count To 1 Step -1
        Set o = mItems(k)
        For Each y In o("atoms")
            If names.Exists(y("name")) Then all.Add o: Exit For
        Next
    Next
    For Each v In names.Keys
        part = ""
        For Each o In all
            For Each y In o("atoms")
                If StrComp(y("name"), v, vbTextCompare) = 0 And (Len(part) = 0 Or part = "x") Then part = IIf(FitsOne(y, o, c), PartFor(y, c), "x")
                If StrComp(y("name"), v, vbTextCompare) = 0 And Not FitsOne(y, o, c) Then part = "x": Exit For
            Next
            If part = "x" Then Exit For
        Next
        If part <> "x" Then d.Bookmarks.Add CStr(v), SKW_RfPart(d, c, part)
        names(v) = (part <> "x")
    Next
    For Each o In all
        n = n + 1
        For k = o("atoms").Count To 1 Step -1
            Set y = o("atoms")(k)
            If names.Exists(y("name")) Then
                If names(y("name")) Then
                    y("f").Update
                ElseIf OnePlace(o) Then
                    bad = RewriteItem(d, o, c)
                    Exit For
                Else
                    bad = Rewrite(d, FieldRange(o, y), c, "number", False)
                End If
                If Len(bad) > 0 Then Exit Function
            End If
        Next
    Next
    PointNow = Points(n) & SKW_RfCalled(c) & ". One Ctrl+Z takes it back."
End Function

Private Function FieldRange(ByVal it As Object, ByVal y As Object) As Object
    Dim r As Object
    Set r = it("st").Duplicate
    r.SetRange y("f").Code.Start - 1, y("f").Result.End + 1
    Set FieldRange = r
End Function

' The part of c a reference reads, when it keeps its field: what it read before, or its number or label.
Private Function PartFor(ByVal y As Object, ByVal c As Object) As String
    If Not c.Exists("whole") Then PartFor = "all": Exit Function
    PartFor = y("part")
    If Len(PartFor) = 0 Then PartFor = IIf(LCase$(y("name")) Like "_ref*#n", "number", "label")
    If PartFor = "after" Then PartFor = "words"
    If y("type") = wdFieldPageRef Then PartFor = "label"
End Function

' Whether a reference's field can read c as it is: the same kind of thing, and the typed word before it still right.
Private Function FitsOne(ByVal y As Object, ByVal it As Object, ByVal c As Object) As Boolean
    Dim part As String, w As String
    If y("type") = wdFieldPageRef Or y("type") = wdFieldHyperlink Then FitsOne = True: Exit Function
    If y("type") <> wdFieldRef Then Exit Function
    part = PartFor(y, c)
    If SKW_RfPart(SKW_RgDocNow(), c, part) Is Nothing Then Exit Function
    If y("counted") Then
        If c.Exists("whole") Or Len(c("number")) = 0 Then Exit Function
    ElseIf Not c.Exists("whole") Then
        If y("part") <> "all" And y("part") <> "words" Then Exit Function
    End If
    w = LCase$(Trim$(it("lead")))
    If Len(w) > 0 Then
        If w Like "fig*" Then w = "figure"
        If Right$(w, 1) = "s" Then w = Left$(w, Len(w) - 1)
        If c("kind") = "Heading" Then
            If w <> "section" Or Not c("number") Like "[0-9]*" Then Exit Function
        ElseIf w <> LCase$(c("kind")) Then
            Exit Function
        End If
    End If
    FitsOne = True
End Function

Private Function Fits(ByVal it As Object, ByVal c As Object) As Boolean
    Dim y As Object
    For Each y In it("atoms")
        If Not FitsOne(y, it, c) Then Exit Function
    Next
    Fits = True
End Function

' A row that points to one place, written new for c with the same way of reading.
Private Function RewriteItem(ByVal d As Object, ByVal it As Object, ByVal c As Object) As String
    Dim y As Object, reads As String, page As Boolean, r As Object
    For Each y In it("atoms")
        If y("type") = wdFieldPageRef Then
            page = True
        ElseIf y("part") = "words" Or y("part") = "after" Or (y("part") = "all" And Not y("counted")) Then
            reads = IIf(reads = "label", "title", "words")
        ElseIf Len(it("lead")) = 0 And (y("counted") Or y("part") = "number") Then
            reads = "number"
        Else
            reads = "label"
        End If
    Next
    Set r = it("r").Duplicate
    If Len(reads) = 0 Then reads = "page"
    If Len(c("number")) = 0 And reads <> "page" Then reads = "words"
    RewriteItem = Rewrite(d, r, c, reads, page)
End Function

Private Function Rewrite(ByVal d As Object, ByVal r As Object, ByVal c As Object, ByVal reads As String, ByVal page As Boolean) As String
    Dim parts As New Collection, all As Collection, w As Variant, bad As String
    If reads = "page" Then
        parts.Add Array("", SKW_RgPageCode(c), c)
    Else
        If reads = "label" And Len(c("number")) = 0 Then reads = "words"
        Set all = SKW_RgOneRef(c, reads, page, bad)
        If Len(bad) > 0 Then Rewrite = bad: Exit Function
        For Each w In all
            If w(2) Is Nothing Then parts.Add Array(w(0), "") Else parts.Add Array("", w(1), w(2))
        Next
    End If
    Rewrite = SKW_RgWrite(d, r, parts)
End Function

Private Function LinkNow(ByVal d As Object, ByVal it As Object, ByRef bad As String) As String
    Dim parts As New Collection, k As Long, w As Variant, c As Object, one As Collection, says As String, s As String
    If it("nums").Count = 1 Then
        Set c = it("nums")(1)
        Set one = SKW_RgOneRef(c, "label", False, bad)
        If Len(bad) > 0 Then Exit Function
        For Each w In one
            says = says & w(0)
            If w(2) Is Nothing Then parts.Add Array(w(0), "") Else parts.Add Array("", w(1), w(2))
        Next
        If Replace(says, ChrW(160), " ") <> Replace(it("reads"), ChrW(160), " ") And c("number") Like "[0-9]*" Then
            Set parts = New Collection                ' "table 2-1" and "Fig. 2-1" keep the word that was typed
            parts.Add Array(it("word") & " ", "")
            parts.Add SKW_RgNumber(c)
        ElseIf c("kind") <> "Heading" And Replace(says, ChrW(160), " ") <> Replace(it("reads"), ChrW(160), " ") Then
            Set parts = New Collection
            parts.Add Array(it("word") & " ", "")
            parts.Add SKW_RgNumber(c)
        End If
    Else
        parts.Add Array(it("word") & " ", "")
        For k = 1 To it("nums").Count
            s = it("seps")(k)
            If k > 1 Then
                If Not SKW_TeRx(",|\b(?:and|or)\b", True).Test(s) Then s = SKW_RgJoin()       ' a range takes the word set on Rules
                parts.Add Array(s, "")
            End If
            parts.Add SKW_RgNumber(it("nums")(k))
        Next
    End If
    bad = SKW_RgWrite(d, it("r"), Clean(parts))
    LinkNow = IIf(it("nums").Count = 1, "It is live now, and follows " & SKW_RfCalled(it("nums")(1)) & ".", "Every number in it is live now.") & " One Ctrl+Z takes it back."
End Function

' SKW_RgWrite takes words or a code, not both.
Private Function Clean(ByVal parts As Collection) As Collection
    Dim p As Variant
    Set Clean = New Collection
    For Each p In parts
        If Len(p(1)) > 0 Then Clean.Add Array("", p(1), p(2)) Else Clean.Add p
    Next
End Function

Private Function FixNow(ByVal d As Object) As String
    Dim done As New Collection, leftOver As New Collection, reasons As Object, it As Object, x As Object, n As Long, k As Long, hit As Boolean
    Set reasons = CreateObject("Scripting.Dictionary")
    reasons.CompareMode = vbTextCompare
    SKW_RefRepair d, mOnIt, done, leftOver, reasons
    For Each it In mItems
        hit = False
        For Each x In it("atoms")
            If x("state") <> "OK" And d.Bookmarks.Exists(x("name")) Then x("f").Update: hit = hit Or x("sure")
        Next
        If hit Then n = n + 1
        If it("state") <> "OK" And Not hit Then k = k + 1
    Next
    FixNow = IIf(n = 0, "None was sure enough to fix.", n & IIf(n = 1, " reference", " references") & " put right." & IIf(k = 0, " Nothing is left to look at.", " " & k & " left for you to look at.") & " One Ctrl+Z takes it back.")
End Function
