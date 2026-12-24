Attribute VB_Name = "SKW_TeLists"
' =====================================================================
' Stationkeeper Tools: Fix List Punctuation and Fix Heading Case (1.50.0; TE6 and TE7 of
' claude/stationkeeper-technical-editing-direction.md, "Later groups", with Stationkeeper 4.263.0 and 4.264.0).
' His cards of 2026-12-20: G8 "Chicago: period only on sentences" (15:00 MT) and G2 "Title case 1-3, sentence below"
' (15:02 MT); his answer of 2026-12-18 Q7 "Tracked for words, plain for marks".
'   FixListPunctuation  vertical lists (Word's bullets and numbers, or typed ones): each item starts with a capital
'                       (a tracked change with a comment), end marks as Rules says (Chicago 6.142: a period only when the
'                       items are sentences, and then on every item; plain edits), and a lead-in that is a full sentence
'                       ends with a colon (Chicago 6.140; plain).
'   FixHeadingCase      each heading in the case Rules gives its level (Heading 1 to 3 title case and Heading 4 and lower
'                       sentence case unless Rules says otherwise), as tracked changes with a comment naming the rule.
' The same rules as the app (techforms.lists and techheads.py). Both ask before changing anything and are one Undo.
' =====================================================================
Option Explicit

Private Const FINITE As String = "|is|are|was|were|will|can|may|must|should|would|could|has|have|had|does|did|provides|includes|supports|uses|ensures|allows|enables|requires|reduces|keeps|meets|gives|makes|runs|tracks|holds|reads|writes|sends|checks|covers|handles|manages|delivers|performs|maintains|owns|leads|shows|lets|needs|becomes|stays|remains|takes|works|reports|reviews|builds|tests|trains|plans|sets|brings|cuts|saves|adds|"
Private Const SMALL As String = "|a|an|the|and|but|for|or|nor|as|at|by|in|of|off|on|to|up|via|per|from|into|onto|over|upon|with|down|near|past|like|than|out|vs|vs.|"
Private Const PARTS As String = "|section|volume|vol|figure|table|attachment|appendix|exhibit|chapter|part|annex|clin|"
Private Const CASE_DEFAULTS As String = "Title case|Title case|Title case|Sentence case"
Private Const LIST_NOTE As String = "Lists: each item in a vertical list starts with a capital (Chicago 6.142, as Rules keeps it)."

Private Function Rx(ByVal pat As String, Optional ByVal ic As Boolean = False) As Object
    Set Rx = SKW_TeRx(pat, ic)
End Function

Private Function Bullet() As Object
    Set Bullet = Rx("^\s*(?:[" & ChrW(8226) & ChrW(9702) & ChrW(9642) & ChrW(9679) & ChrW(9675) & ChrW(9632) & "\-" & ChrW(8211) & _
                    "*]|\(?\d{1,2}[.)]|\(?[a-z][.)])\s+")
End Function

Private Function Trimmed(ByVal t As String) As String
    Do While Len(t) > 0 And InStr(" " & vbTab & vbCr & vbLf & Chr$(7) & Chr$(11) & ChrW(160), Right$(t, 1)) > 0
        t = Left$(t, Len(t) - 1)
    Loop
    Trimmed = t
End Function

' An item reads as a sentence: two sentences in it, or five words or more with a verb after the first word.
Public Function SKW_TeIsSentence(ByVal t As String) As Boolean
    Dim ws As Variant, i As Long, w As String
    t = Trim$(Trimmed(t))
    If Rx("[.!?]\s+[A-Z]").Test(t) Then SKW_TeIsSentence = True: Exit Function
    ws = Split(Rx("\s+").Replace(t, " "), " ")
    If UBound(ws) < 4 Then Exit Function
    For i = 1 To UBound(ws)
        w = LCase$(ws(i))
        Do While Len(w) > 0 And InStr(",.;:()", Right$(w, 1)) > 0: w = Left$(w, Len(w) - 1): Loop
        If InStr(FINITE, "|" & w & "|") > 0 Then SKW_TeIsSentence = True: Exit Function
    Next
End Function

Private Function IsItem(ByVal p As Object) As Boolean
    Dim nm As String
    On Error Resume Next
    If p.OutlineLevel <> wdOutlineLevelBodyText Then Exit Function
    nm = LCase$(p.Style.NameLocal)
    If nm Like "heading*" Or nm Like "toc*" Or nm Like "caption*" Or nm Like "title*" Then Exit Function
    If p.Range.Information(wdWithInTable) Then Exit Function
    If Len(Trim$(Trimmed(p.Range.Text))) = 0 Then Exit Function
    IsItem = (p.Range.ListFormat.ListType <> 0) Or Bullet().Test(p.Range.Text) Or nm Like "list*"
End Function

Private Sub AddEdit(ByVal edits As Collection, ByVal rule As String, ByVal p As Object, ByVal t As String, ByVal i As Long, ByVal raw As String, ByVal fixTo As String, ByVal tracked As Boolean, _
                    ByVal note As String, ByVal words As String)
    Dim x As Object, r As Object
    Set r = p.Range.Duplicate
    If Not SKW_TeSpan(r, p.Range.Start, t, i, Len(raw)) Then Exit Sub
    Set x = CreateObject("Scripting.Dictionary")
    x("rule") = rule
    x("at") = r.Start: x("raw") = raw: x("fix") = fixTo: x("tracked") = tracked: x("note") = note: x("words") = words
    edits.Add x
End Sub

' The changes for one list (i in AddEdit: the letter's place in t, from 0; t as SKW_TeParaText last read p): lead is the paragraph before it (Nothing when none), items its paragraphs.
Private Sub ListEdits(ByVal lead As Object, ByVal items As Collection, ByVal way As String, ByVal edits As Collection)
    Dim p As Object, t As String, off As Long, body As String, core As String, anySent As Boolean, want As Boolean
    Dim m As Object, last As Object, wd As String, lt As String, cm As Object
    For Each p In items
        t = SKW_TeParaText(p)
        Set m = Bullet().Execute(t)
        off = 0
        If m.Count > 0 Then off = m(0).Length
        If SKW_TeIsSentence(Mid$(t, off + 1)) Then anySent = True
    Next
    Select Case way
        Case "Period on every item": want = True
        Case "No end marks": want = False
        Case Else: want = anySent
    End Select
    If Not lead Is Nothing And SKW_TeRuleOn("list_lead") Then
        t = SKW_TeParaText(lead)
        lt = Trimmed(t)
        If Right$(lt, 1) = "." And UBound(Split(Trim$(lt), " ")) >= 3 And Not lead.Range.Information(wdWithInTable) And _
           lead.OutlineLevel = wdOutlineLevelBodyText Then
            AddEdit edits, "list_lead", lead, t, Len(lt) - 1, ".", ":", False, "", Right$(lt, 30) & "  ->  :"
        End If
    End If
    For Each p In items
        t = SKW_TeParaText(p)
        Set m = Bullet().Execute(t)
        off = 0
        If m.Count > 0 Then off = m(0).Length
        body = Mid$(t, off + 1)
        core = Trimmed(body)
        If Len(core) = 0 Or Right$(core, 1) = ":" Then GoTo NextItem
        If SKW_TeRuleOn("list_caps") Then
            Set cm = Rx("^[""" & ChrW(8220) & "(]?([a-z][\w'" & ChrW(8217) & "\-]*)").Execute(body)
            If cm.Count > 0 Then
                wd = cm(0).SubMatches(0)
                If Not (Len(wd) > 1 And Mid$(wd, 2, 1) Like "[A-Z]") Then
                    AddEdit edits, "list_caps", p, t, off + cm(0).Length - Len(wd), Left$(wd, 1), UCase$(Left$(wd, 1)), True, LIST_NOTE, _
                        wd & "  ->  " & UCase$(Left$(wd, 1)) & Mid$(wd, 2)
                End If
            End If
        End If
        If SKW_TeRuleOn("list_punct") Then
            Set last = Rx("[\w)%\]""" & ChrW(8221) & ChrW(8217) & "']+(?:[;,]\s*(?:and|or)|[.;,:!?])?$").Execute(core)
            If last.Count > 0 Then
                wd = Rx("(?:[;,]\s*(?:and|or)|[.;,:!?])$").Replace(last(0).Value, "")
                If want And InStr(".!?", Right$(core, 1)) = 0 Then
                    AddEdit edits, "list_punct", p, t, off + last(0).FirstIndex, last(0).Value, wd & ".", False, "", last(0).Value & "  ->  " & wd & "."
                ElseIf Not want And Rx("(?:[;,]\s*(?:and|or)|[.;,])$").Test(core) Then
                    AddEdit edits, "list_punct", p, t, off + last(0).FirstIndex, last(0).Value, wd, False, "", last(0).Value & "  ->  " & wd
                End If
            End If
        End If
NextItem:
    Next
End Sub

' The changes Fix List Punctuation makes, in document order.
Public Function SKW_TeListEdits(ByVal d As Object) As Collection
    Dim edits As New Collection, p As Object, items As Collection, lead As Object, prev As Object, way As String
    Set SKW_TeListEdits = edits
    If Not (SKW_TeRuleOn("list_punct") Or SKW_TeRuleOn("list_caps") Or SKW_TeRuleOn("list_lead")) Then Exit Function
    way = SKW_TeRuleValue("list_punct", "Period only on sentences")
    Set items = New Collection
    SKW_TeStart d
    For Each p In d.Paragraphs
        If IsItem(p) Then
            If items.Count = 0 Then Set lead = prev
            items.Add p
        Else
            If items.Count >= 2 Then ListEdits lead, items, way, edits
            Set items = New Collection
            If Len(Trim$(Trimmed(p.Range.Text))) > 0 Then Set prev = p
        End If
    Next
    If items.Count >= 2 Then ListEdits lead, items, way, edits
End Function

' Applies edits (document order) from last to first: marks as plain edits, words tracked with their comment. One Undo.
Private Function Apply(ByVal d As Object, ByVal edits As Collection, ByVal title As String, ByRef n As Long) As String
    Dim msg As String, track As Boolean, i As Long, x As Object, r As Object
    msg = SKW_Begin(title, True)
    If Len(msg) > 0 Then Apply = msg: Exit Function
    track = d.TrackRevisions
    On Error GoTo Fail
    For i = edits.Count To 1 Step -1
        Set x = edits(i)
        Set r = d.Range(x("at"), x("at") + Len(x("raw")))
        If r.Text = x("raw") Then
            d.TrackRevisions = x("tracked")
            r.Text = x("fix")
            If Len(x("note")) > 0 Then d.Comments.Add d.Range(x("at"), x("at") + Len(x("fix"))), x("note") & " Was: " & x("raw")
            n = n + 1
        End If
    Next
    d.TrackRevisions = track
    SKW_Finish
    Exit Function
Fail:
    msg = Err.Description
    On Error Resume Next
    d.TrackRevisions = track
    SKW_Finish
    Apply = "Stopped: " & msg & ". Press Ctrl+Z to undo what was done."
End Function

Private Function Listing(ByVal edits As Collection) As String
    Dim i As Long, s As String
    For i = 1 To edits.Count
        If i <= 12 Then s = s & vbCr & "  " & edits(i)("words")
    Next
    If edits.Count > 12 Then s = s & vbCr & "  and " & (edits.Count - 12) & " more"
    Listing = s
End Function

Public Function SKW_FixListPunctuation(ByVal ask As Boolean) As String
    Dim d As Object, edits As Collection, n As Long, msg As String
    If Documents.Count = 0 Then SKW_FixListPunctuation = "Open a document first.": Exit Function
    Set d = ActiveDocument
    Application.ScreenUpdating = False
    Set edits = SKW_TeListEdits(d)
    Application.ScreenUpdating = True
    If edits.Count = 0 Then SKW_FixListPunctuation = "The lists follow the rules in use: nothing to fix.": Exit Function
    If ask And Not SKW_IsQuiet() Then
        If MsgBox(edits.Count & " change(s) in the vertical lists:" & Listing(edits) & vbCr & vbCr & _
            "End marks and colons are plain edits; capitals are tracked changes, each with a comment naming the rule. Make them?", _
            vbYesNo + vbQuestion, SKW_APP) <> vbYes Then
            SKW_FixListPunctuation = "Nothing was changed."
            Exit Function
        End If
    End If
    msg = Apply(d, edits, "Fix list punctuation", n)
    If Len(msg) > 0 Then SKW_FixListPunctuation = msg: Exit Function
    SKW_FixListPunctuation = "Made " & n & " change(s) in the lists (rule: " & SKW_TeRuleValue("list_punct", "Period only on sentences") & _
        "). One Ctrl+Z undoes it all."
End Function

' ---------------------------------------------------------------------
' Heading case
' ---------------------------------------------------------------------
Private Function Cap(ByVal w As String) As String
    Cap = UCase$(Left$(w, 1)) & Mid$(w, 2)
End Function

' A word kept as written: an acronym, a capital inside it, a numeral, or a proper noun written with its capital.
Private Function Kept(ByVal w As String, ByVal proper As Object) As Boolean
    Dim core As String
    core = w
    Do While Len(core) > 0 And InStr(".'" & ChrW(8217), Right$(core, 1)) > 0: core = Left$(core, Len(core) - 1): Loop
    core = Rx("['" & ChrW(8217) & "]s$").Replace(core, "")
    If Rx("\d").Test(core) Then Kept = True: Exit Function
    If Len(core) > 1 Then
        If Rx("[A-Z]").Test(Mid$(core, 2)) Then Kept = True: Exit Function
    End If
    If Left$(core, 1) Like "[A-Z]" And proper.Exists(LCase$(core)) Then Kept = True
End Function

Private Function TitleWord(ByVal w As String, ByVal first As Boolean, ByVal last As Boolean, ByVal proper As Object) As String
    Dim parts As Variant, i As Long, s As String
    If InStr(w, "-") > 0 Then
        parts = Split(w, "-")
        For i = 0 To UBound(parts)
            If Kept(CStr(parts(i)), proper) Then
                s = s & IIf(i > 0, "-", "") & parts(i)
            ElseIf (i = 0 And first) Or InStr(SMALL, "|" & LCase$(parts(i)) & "|") = 0 Then
                s = s & IIf(i > 0, "-", "") & Cap(CStr(parts(i)))
            Else
                s = s & IIf(i > 0, "-", "") & LCase$(parts(i))
            End If
        Next
        TitleWord = s
    ElseIf Kept(w, proper) Then
        TitleWord = w
    ElseIf Not first And Not last And InStr(SMALL, "|" & LCase$(w) & "|") > 0 Then
        TitleWord = LCase$(w)
    Else
        TitleWord = Cap(w)
    End If
End Function

Private Function SentenceWord(ByVal w As String, ByVal first As Boolean, ByVal proper As Object, ByVal prev As String) As String
    Dim parts As Variant, i As Long, s As String
    If Kept(w, proper) Then SentenceWord = w: Exit Function
    If first Then SentenceWord = Cap(w): Exit Function
    If InStr(PARTS, "|" & Replace(LCase$(prev), ".", "") & "|") > 0 And Left$(w, 1) Like "[A-Z]" And Len(w) <= 3 Then SentenceWord = w: Exit Function
    parts = Split(w, "-")
    For i = 0 To UBound(parts)
        s = s & IIf(i > 0, "-", "") & IIf(Kept(CStr(parts(i)), proper), parts(i), LCase$(parts(i)))
    Next
    SentenceWord = s
End Function

' The heading's words in the case Rules says ("Title case" or "Sentence case"), as Stationkeeper's techheads.cased.
Public Function SKW_TeCased(ByVal txt As String, ByVal way As String, ByVal proper As Object) As String
    Dim toks As Object, i As Long, n As Long, idx() As Long, cnt As Long, out() As String, w As String, prev As String
    Dim afterColon As Boolean, between As String, k As Long, nxt As String
    Set toks = Rx("[A-Za-z][A-Za-z'" & ChrW(8217) & ".]*(?:-[A-Za-z0-9][A-Za-z'" & ChrW(8217) & "]*)*|[^A-Za-z]+").Execute(txt)
    If toks.Count = 0 Then SKW_TeCased = txt: Exit Function
    ReDim out(0 To toks.Count - 1)
    ReDim idx(0 To toks.Count - 1)
    For i = 0 To toks.Count - 1
        out(i) = toks(i).Value
        If out(i) Like "[A-Za-z]*" Then idx(cnt) = i: cnt = cnt + 1
    Next
    afterColon = True
    For n = 0 To cnt - 1
        i = idx(n)
        w = toks(i).Value
        If n > 0 Then
            between = ""
            For k = idx(n - 1) + 1 To i - 1
                between = between & toks(k).Value
            Next
            If Rx("[:?!" & ChrW(8212) & ChrW(8211) & "]\s*$").Test(between) Then afterColon = True
        End If
        If way = "Title case" Then
            out(i) = TitleWord(w, afterColon, n = cnt - 1, proper)
        Else
            nxt = ""
            If i + 1 < toks.Count Then nxt = toks(i + 1).Value
            If i + 2 < toks.Count Then nxt = nxt & toks(i + 2).Value
            If InStr(PARTS, "|" & LCase$(w) & "|") > 0 And Not Rx("^\s+[A-Z0-9]").Test(nxt) Then
                out(i) = IIf(afterColon, w, LCase$(w))
            ElseIf InStr(PARTS, "|" & LCase$(w) & "|") > 0 And Left$(w, 1) Like "[A-Z]" Then
                out(i) = w
            Else
                out(i) = SentenceWord(w, afterColon, proper, prev)
            End If
        End If
        prev = w
        afterColon = False
    Next
    SKW_TeCased = Join(out, "")
End Function

' Proper nouns the heading case leaves capitalized: SKW_TeProper's, and words the body capitalizes mid-sentence and
' never writes in lower case.
Private Function HeadProper(ByVal d As Object) As Object
    Dim m As Object, caps As Object, lower As Object, p As Object, x As Object, k As Variant
    Set m = SKW_TeProper()
    Set caps = CreateObject("Scripting.Dictionary")
    Set lower = CreateObject("Scripting.Dictionary")
    For Each p In d.Paragraphs
        If SKW_TeRunning(p) Then
            For Each x In Rx("([a-z,;]\s)([A-Z][a-z]+)\b|\b([a-z]+)\b").Execute(p.Range.Text)
                If Len(x.SubMatches(1)) > 0 Then caps(LCase$(x.SubMatches(1))) = 1 Else lower(x.SubMatches(2)) = 1
            Next
        End If
    Next
    For Each k In caps.Keys
        If Not lower.Exists(k) And Not m.Exists(k) Then m(k) = "Draft"
    Next
    Set HeadProper = m
End Function

' The changes Fix Heading Case makes: one edit for each heading word whose case changes, and one comment per heading.
Public Function SKW_TeHeadEdits(ByVal d As Object) As Collection
    Dim edits As New Collection, p As Object, lv As Long, t As String, way As String, proper As Object, num As Object
    Dim a As Long, body As String, want As String, i As Long, note As String, firstAt As Long, had As Long, defs As Variant, x As Object, pt As String
    Set SKW_TeHeadEdits = edits
    If Not SKW_TeRuleOn("heading_case") Then Exit Function
    defs = Split(CASE_DEFAULTS, "|")
    SKW_TeStart d
    Set num = Rx("^\s*(?:(?:[A-Z]\.)?\d+(?:\.\d+)*\.?|[A-Z]\.|[IVXLC]+\.|\(?[a-z0-9]{1,2}\))[ \t" & ChrW(160) & "]+")
    For Each p In d.Paragraphs
        lv = 0
        On Error Resume Next
        lv = p.OutlineLevel
        If LCase$(p.Style.NameLocal) Like "title*" Or LCase$(p.Style.NameLocal) Like "subtitle*" Then lv = 0
        On Error GoTo 0
        If lv >= 1 And lv <= 9 Then
            pt = SKW_TeParaText(p)
            t = Trimmed(pt)
            If Len(t) > 0 And UCase$(t) <> t And Rx("[a-z]").Test(t) Then
                If lv > 4 Then lv = 4
                way = SKW_TeRuleValue("heading_case_" & lv, CStr(defs(lv - 1)))
                If way = "Title case" Or way = "Sentence case" Then
                    If proper Is Nothing Then Set proper = HeadProper(d)
                    a = 0
                    If num.Test(t) Then a = num.Execute(t)(0).Length
                    body = Mid$(t, a + 1)
                    want = SKW_TeCased(body, way, proper)
                    If want <> body Then
                        note = "Headings: Heading " & lv & " in " & LCase$(way) & " (Rules; Chicago 2.65, one case for each heading level" & _
                            IIf(way = "Title case", "; title case by Chicago 8.159 to 8.162).", ").")
                        firstAt = 0: had = edits.Count
                        For i = 1 To Len(body)
                            If Mid$(body, i, 1) <> Mid$(want, i, 1) Then
                                AddEdit edits, "heading_case", p, pt, a + i - 1, Mid$(body, i, 1), Mid$(want, i, 1), True, "", ""
                                If firstAt = 0 And edits.Count > had Then firstAt = edits.Count
                            End If
                        Next
                        If firstAt > 0 Then
                            Set x = edits(firstAt)
                            x("note") = note
                            x("words") = body & "  ->  " & want
                            x("head") = SKW_TeAt(p.Range.Start, a) & "|" & Len(body)
                            x("body") = body: x("want") = want
                        End If
                    End If
                End If
            End If
        End If
    Next
End Function

' One heading's words from body to want at a place, letter by letter as tracked changes, with its comment (1.59.0, the
' Technical Edit window). False when the words are not there any more.
Public Function SKW_TeHeadOne(ByVal d As Object, ByVal at As Long, ByVal body As String, ByVal want As String, ByVal note As String) As Boolean
    Dim r As Object, i As Long
    Set r = d.Range(at, at + Len(body))
    If r.Text <> body Then Exit Function
    d.TrackRevisions = True
    For i = Len(body) To 1 Step -1
        If Mid$(body, i, 1) <> Mid$(want, i, 1) Then
            Set r = d.Range(at + i - 1, at + i)
            r.Text = Mid$(want, i, 1)
        End If
    Next
    SKW_TeHeadOne = True
    Set r = d.Range(at, at).Paragraphs(1).Range
    r.MoveEnd wdCharacter, -1
    d.Comments.Add r, note
End Function

Public Function SKW_FixHeadingCase(ByVal ask As Boolean) As String
    Dim d As Object, edits As Collection, x As Object, n As Long, msg As String, shown As New Collection, heads As Long
    Dim track As Boolean, i As Long, r As Object, hd As Variant
    If Documents.Count = 0 Then SKW_FixHeadingCase = "Open a document first.": Exit Function
    If Not SKW_TeRuleOn("heading_case") Then
        SKW_FixHeadingCase = "The heading case rule is off for this effort (Stationkeeper: Rules, Writing), so nothing was checked."
        Exit Function
    End If
    Set d = ActiveDocument
    Application.ScreenUpdating = False
    Set edits = SKW_TeHeadEdits(d)
    Application.ScreenUpdating = True
    For Each x In edits
        If Len(x("words")) > 0 Then shown.Add x: heads = heads + 1
    Next
    If heads = 0 Then SKW_FixHeadingCase = "The headings are in the case Rules gives their level: nothing to fix.": Exit Function
    If ask And Not SKW_IsQuiet() Then
        If MsgBox(heads & " heading(s) not in the case Rules gives their level:" & Listing(shown) & vbCr & vbCr & _
            "Change them as tracked changes, each heading with a comment naming the rule?", vbYesNo + vbQuestion, SKW_APP) <> vbYes Then
            SKW_FixHeadingCase = "Nothing was changed."
            Exit Function
        End If
    End If
    msg = SKW_Begin("Fix heading case", True)
    If Len(msg) > 0 Then SKW_FixHeadingCase = msg: Exit Function
    track = d.TrackRevisions
    On Error GoTo Fail
    d.TrackRevisions = True
    For i = edits.Count To 1 Step -1
        Set x = edits(i)
        Set r = d.Range(x("at"), x("at") + 1)
        If r.Text = x("raw") Then
            r.Text = x("fix")
            n = n + 1
        End If
        If Len(x("note")) > 0 Then
            hd = Split(x("head"), "|")
            Set r = d.Range(CLng(hd(0)), CLng(hd(0))).Paragraphs(1).Range
            r.MoveEnd wdCharacter, -1
            d.Comments.Add r, x("note")
        End If
    Next
    d.TrackRevisions = track
    SKW_Finish
    SKW_FixHeadingCase = "Changed the case in " & heads & " heading(s) as tracked changes, each with a comment naming the rule." & vbCr & _
        "Review > Next to go through them. One Ctrl+Z undoes it all."
    Exit Function
Fail:
    msg = Err.Description
    On Error Resume Next
    d.TrackRevisions = track
    SKW_Finish
    SKW_FixHeadingCase = "Stopped: " & msg & ". Press Ctrl+Z to undo what was done."
End Function

' ---------------------------------------------------------------------
' The tools
' ---------------------------------------------------------------------

' Vertical lists to the rules in use: each item starts with a capital (a tracked change with a comment), end marks as Rules says (Chicago: a period only when the items are sentences, then on every item) and a lead-in sentence ends with a colon (plain edits). Asks first; one Ctrl+Z undoes it.
Public Sub FixListPunctuation()
    SKW_Say SKW_FixListPunctuation(True)
End Sub

' Each heading in the case Rules gives its level (Heading 1 to 3 title case and lower levels sentence case, unless Rules says otherwise), as tracked changes with a comment naming the rule. Acronyms, numbered parts and proper nouns keep their capitals. Asks first; one Ctrl+Z undoes it.
Public Sub FixHeadingCase()
    SKW_Say SKW_FixHeadingCase(True)
End Sub
