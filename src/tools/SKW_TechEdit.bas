Attribute VB_Name = "SKW_TechEdit"
' =====================================================================
' Stationkeeper Tools: Technical Edit (1.43.0; TE1 and TE4 of claude/stationkeeper-technical-editing-direction.md).
'   RulesInUse (1.45.0)    report: the rules in use (the app's Rules page; RU4 of claude/stationkeeper-rules-direction.md)
'                          and which set they came from: the linked effort or the Global Standards workbook's Rules tab.
' His answers of 2026-12-18: "App finds, Word fixes, one list"; "Capitalized when numbered" (Section L.4, Volume II,
' Figure 3 keep their capital; "the section" is lower case); "Tracked for words, plain for marks".
'   TechnicalEditLists     report: the lists the technical edit tools read (style terms, known words, edit rules,
'                          keep together, proper nouns) and where each comes from: the linked effort (written by
'                          the Stationkeeper app's Style Sheet page) or the Global Standards workbook.
'   MakeLowerCaseHere      the capitalized word at the cursor (or each one in the selection) made lower case as a
'                          tracked change, with a comment naming the rule.
'   FixCapitals            finds capitals mid-sentence on words that are not proper nouns, asks, then makes them lower
'                          case as tracked changes with a comment each. The same rule as the app's Capitals check.
'   AddAsProperNoun        the word at the cursor goes on the effort's proper nouns (proper_nouns_word.json beside the
'                          effort's data; the app takes it in), so neither tool flags it again.
' The capitals rule, here and in the app (techcaps.py): a word of one capital and small letters, in running text (not a
' heading, caption, table of contents or table), not first in its sentence (or after a colon, a list mark or an enumerator such as (a)), not "I",
' not beside another capitalized word (a name like "Night Watch Office", "of", "and", "the", "for" between), not a
' proper noun or an acronym on the lists, not a numbered part (Section, Volume, Vol., Figure, Table, Attachment,
' Appendix, Exhibit, Chapter followed by its number or letter), whose lower case is an ordinary word, and not a word
' the document capitalizes three times or more mid-sentence and never writes in lower case (numbered-part words aside).
' =====================================================================
Option Explicit

Private Const TE_WORD_FILE As String = "proper_nouns_word.json"
Private Const TE_PARTS As String = "|section|volume|vol|figure|table|attachment|appendix|exhibit|chapter|"
Private Const TE_SMALL As String = "|of|and|the|for|"
Private Const TE_LEAD As String = "|the|a|an|this|that|these|those|our|their|its|each|every|all|any|no|we|it|in|on|for|to|with|by|as|at|if|when|"
Private Const TE_RULE_NOTE As String = "Capitals: lower case mid-sentence. Not a proper noun on this effort's lists (Chicago 8.1; numbered parts such as Section L.4 keep their capital)."
Private Const NOT_SLIDES As String = "|numbers_small|num_start|long_sentence|list_lead|short_last|blank_paras|captions|"     ' off for slides unless Rules says Yes
Public SKW_TeDeck As Object          ' the deck a scan is for (the Technical Edit window for PowerPoint), or Nothing for a document
Private mAdded As Object             ' proper nouns added from Word in this session (lower case key)
Private mSpell As Object             ' lower-case word -> Word spells it (True/False)

' Lists what the technical edit tools read: the style sheet's terms, known words, edit rules, keep-together list and proper nouns, each with its count and where it comes from (the linked effort or the Global Standards workbook), and the effort's settings. Changes nothing.
Public Sub TechnicalEditLists()
    SKW_Show SKW_TechnicalEditLists()
End Sub

' Lists the rules in use, writing and look, as the Stationkeeper app's Rules page keeps them: each rule's value, whether it is on, where its value came from, and which set this is (the linked effort, or the Global Standards workbook's Rules tab). Changes nothing.
Public Sub RulesInUse()
    SKW_Show SKW_RulesInUse()
End Sub

' Makes the capitalized word at the cursor, or each capitalized word in the selection, lower case as a tracked change with a comment naming the rule. One Ctrl+Z undoes it.
Public Sub MakeLowerCaseHere()
    SKW_Say SKW_MakeLowerCaseHere()
End Sub

' Finds capitals mid-sentence on words that are not proper nouns, acronyms or numbered parts, and asks before making them lower case as tracked changes, each with a comment naming the rule. The same rule as the Stationkeeper app's Capitals check. One Ctrl+Z undoes it.
Public Sub FixCapitals()
    SKW_Say SKW_FixCapitals(True)
End Sub

' Adds the word at the cursor to the effort's proper nouns, so the capitals tools leave it alone. The Stationkeeper app takes it in on its Style Sheet page.
Public Sub AddAsProperNoun()
    SKW_Say SKW_AddAsProperNoun()
End Sub

' The right-click (Stationkeeper Ribbon 1.43.0): "lower" or "proper".
Public Sub SKW_TeMenu(ByVal what As String)
    If what = "proper" Then SKW_Say SKW_AddAsProperNoun() Else SKW_Say SKW_MakeLowerCaseHere()
End Sub

' ---------------------------------------------------------------------
' The lists
' ---------------------------------------------------------------------
Private Function Fld(ByVal r As Object, ByVal k As String) As String
    If r Is Nothing Then Exit Function
    If r.Exists(k) Then Fld = Trim$(r(k))
End Function

' Where a list comes from, in words.
Public Function SKW_TeFrom(ByVal sheet As String) As String
    Dim e As Object
    If SKW_FromEffort(sheet) Then
        Set e = SKW_Effort()
        SKW_TeFrom = "The effort " & e("effort") & ", revision " & e("revision")
    ElseIf SKW_WbRows(sheet).Count > 0 Then
        SKW_TeFrom = "Global Standards workbook"
    Else
        SKW_TeFrom = "None yet"
    End If
End Function

Public Function SKW_TechnicalEditLists() As String
    Dim rows As New Collection, v As Variant, c As Collection, r As Object, first As String, n As Long, k As String, onN As Long
    Dim msg As String, summary As String
    Set SKW_LastReport = Nothing
    msg = SKW_Begin("Technical Edit lists", False)
    If Len(msg) > 0 Then SKW_TechnicalEditLists = msg: Exit Function
    For Each v In Array(Array("Style terms", "written", "write"), Array("Known words", "word", ""), Array("Edit rules", "rule", "on"), _
                        Array("Keep together", "text", "kind"), Array("Proper nouns", "word", "source"))
        Set c = SKW_Rows(CStr(v(0)))
        first = "": n = 0: onN = 0
        For Each r In c
            k = Fld(r, CStr(v(1)))
            If Len(k) > 0 Then
                n = n + 1
                If v(0) = "Edit rules" Then
                    If SKW_IsYes(Fld(r, "on")) Then onN = onN + 1 Else first = first & IIf(Len(first) > 0, ", ", "") & k & " (off)"
                ElseIf n <= 8 Then
                    If Len(v(2)) > 0 And Len(Fld(r, CStr(v(2)))) > 0 Then k = k & IIf(v(0) = "Style terms", " -> ", " (") & Fld(r, CStr(v(2))) & IIf(v(0) = "Style terms", "", ")")
                    first = first & IIf(Len(first) > 0, ", ", "") & k
                End If
            End If
        Next
        If v(0) = "Edit rules" Then
            first = onN & " on" & IIf(Len(first) > 0, "; " & first, "")
        ElseIf n > 8 Then
            first = first & ", and " & (n - 8) & " more"
        End If
        rows.Add SKW_Row(v(0), CStr(n), SKW_TeFrom(CStr(v(0))), first)
        summary = summary & v(0) & " " & n & ", "
    Next
    rows.Add SKW_Row("Numbered parts capitalized", SKW_Setting("NumberedPartsCapitalized", "Yes"), "Settings", "Section L.4, Volume II, Figure 3 keep their capital; ""the section"" is lower case")
    rows.Add SKW_Row("Percent", SKW_Setting("PercentStyle", "%"), "Settings", "Numerals with %; the app flags a draft that mixes % and percent")
    SKW_Finish
    summary = Left$(summary, Len(summary) - 2) & "."
    SKW_Report "Technical Edit Lists", "What Keep Together, Fix Capitals and the other technical edit tools read. The Stationkeeper app writes them on its Style Sheet page " & _
        "into the effort's data; with no effort linked, the Global Standards workbook's sheets of the same names are read. " & summary & " Changes nothing.", _
        Array("List", "Count", "From", "What is on it"), rows
    SKW_TechnicalEditLists = summary
End Function

' 1.45.0 (RU4 of claude/stationkeeper-rules-direction.md): the rules in use and which set they came from.
Public Function SKW_RulesInUse() As String
    Dim rows As New Collection, rest As New Collection, r As Object, msg As String, n As Long, offN As Long, src As String
    Dim v As String, setN As Long, x As Variant
    Set SKW_LastReport = Nothing
    msg = SKW_Begin("Rules in use", False)
    If Len(msg) > 0 Then SKW_RulesInUse = msg: Exit Function
    src = SKW_TeFrom("Rules")
    For Each r In SKW_Rows("Rules")
        If Len(Fld(r, "id")) > 0 Then
            n = n + 1
            v = Fld(r, "value")
            If Len(v) = 0 Then v = Fld(r, "on")
            If Len(Fld(r, "on")) > 0 And Not SKW_IsYes(Fld(r, "on")) Then offN = offN + 1
            ' 1.51.0 (RF1): the rules set for this effort come first, each with the standard it departs from
            If SKW_IsYes(Fld(r, "set for effort")) Then
                setN = setN + 1
                rows.Add SKW_Row(Fld(r, "tab"), Fld(r, "rule"), v, Fld(r, "source"), "Yes (standard: " & Fld(r, "standard") & ")")
            Else
                rest.Add SKW_Row(Fld(r, "tab"), Fld(r, "rule"), v, Fld(r, "source"), "")
            End If
        End If
    Next
    For Each x In rest
        rows.Add x
    Next
    SKW_Finish
    If n = 0 Then
        SKW_RulesInUse = "No rules yet: link an effort, or choose the Global Standards workbook (its Rules tab)."
        Exit Function
    End If
    SKW_Report "Rules in Use", "The rules the tools follow, as the Stationkeeper app's Rules page keeps them. From: " & src & ". " & _
        n & " rules, " & offN & " off" & IIf(setN > 0, ", " & setN & " set for this effort (listed first)", "") & ". Changes nothing.", _
        Array("Tab", "Rule", "Value or on", "From", "Set for effort"), rows
    SKW_RulesInUse = n & " rules from " & src & ", " & offN & " off" & IIf(setN > 0, ", " & setN & " set for this effort", "") & "."
End Function

' The proper nouns the capitals tools leave alone: lower-case word -> where it is from.
Public Function SKW_TeProper() As Object
    Dim m As Object, r As Object, w As String, acr As Object, k As Variant, x As Variant, dd As String, data As Object, a As Variant
    Set m = CreateObject("Scripting.Dictionary")
    For Each r In SKW_Rows("Proper nouns")
        w = Fld(r, "word")
        If Len(w) > 0 Then m(LCase$(w)) = IIf(Len(Fld(r, "source")) > 0, Fld(r, "source"), "Proper nouns")
    Next
    ' The app puts the acronym meanings' words on the effort's list; with no effort, take them here.
    If Not SKW_FromEffort("Proper nouns") Then
        Set acr = SKW_AcronymList()
        For Each k In acr.Keys
            For Each x In Split(Replace(Replace(CStr(acr(k)), "-", " "), "/", " "), " ")
                AddCapWord m, CStr(x), "Acronym meaning"
            Next
        Next
    End If
    For Each r In SKW_Rows("Style terms")
        For Each x In Split(Fld(r, "write"), " ")
            AddCapWord m, CStr(x), "Style sheet"
        Next
    Next
    On Error Resume Next
    If Not SKW_TeDeck Is Nothing Then
        dd = SKW_XsDataDir(SKW_TeDeck)
    ElseIf Documents.Count > 0 Then
        dd = SKW_XsDataDir(ActiveDocument)
    End If
    If Len(dd) > 0 Then
        If Len(Dir$(dd & "\" & TE_WORD_FILE)) > 0 Then Set data = SKW_Json(SKW_ReadUtf8(dd & "\" & TE_WORD_FILE))
        If Not data Is Nothing Then
            If TypeName(data("added")) = "Collection" Then
                For Each a In data("added")
                    If IsObject(a) Then
                        If TypeName(a) = "Dictionary" Then
                            If a.Exists("word") Then m(LCase$(CStr(a("word")))) = "Added"
                        End If
                    End If
                Next
            End If
        End If
    End If
    On Error GoTo 0
    If Not mAdded Is Nothing Then
        For Each k In mAdded.Keys
            m(k) = "Added"
        Next
    End If
    Set SKW_TeProper = m
End Function

Private Sub AddCapWord(ByVal m As Object, ByVal w As String, ByVal src As String)
    w = Trim$(w)
    Do While Len(w) > 0 And Not (Right$(w, 1) Like "[A-Za-z]")
        w = Left$(w, Len(w) - 1)
    Loop
    Do While Len(w) > 0 And Not (Left$(w, 1) Like "[A-Za-z]")
        w = Mid$(w, 2)
    Loop
    If Len(w) < 2 Then Exit Sub
    If Not (Left$(w, 1) Like "[A-Z]") Then Exit Sub
    If InStr(TE_SMALL & "the|a|an|or|to|in|on|at|by|with|from|as|is|are|be|", "|" & LCase$(w) & "|") > 0 Then Exit Sub
    If Not m.Exists(LCase$(w)) Then m(LCase$(w)) = src
End Sub

' False when the rule is not in use: off on the Rules tab (1.45.0, Stationkeeper 4.246.0: for every effort or this
' one, or a fixed rule set aside as the customer asks), else off on the effort's style sheet.
Private Function RuleOn(ByVal ruleId As String) As Boolean
    Dim r As Object
    RuleOn = True
    For Each r In SKW_Rows("Rules")
        If LCase$(Fld(r, "id")) = LCase$(ruleId) Then
            If Len(Fld(r, "on")) > 0 Then RuleOn = SKW_IsYes(Fld(r, "on")): Exit Function
            Exit For
        End If
    Next
    For Each r In SKW_Rows("Edit rules")
        If LCase$(Fld(r, "rule")) = LCase$(ruleId) Then
            If Len(Fld(r, "on")) > 0 Then RuleOn = SKW_IsYes(Fld(r, "on"))
            Exit Function
        End If
    Next
End Function

' Whether a rule is in use for the document, or for the deck while SKW_TeDeck is one: there its Slides must be Yes too.
Public Function SKW_TeRuleOn(ByVal ruleId As String) As Boolean
    SKW_TeRuleOn = RuleOn(ruleId)
    If SKW_TeRuleOn And Not SKW_TeDeck Is Nothing Then SKW_TeRuleOn = SKW_TeSlidesOn(ruleId)
End Function

' The rule's Slides column (Stationkeeper 4.367.0): Yes, or No and blank for a rule that is not for slides. With no such
' column, written by an older app, the seven that start at No there are off here too.
Public Function SKW_TeSlidesOn(ByVal ruleId As String) As Boolean
    Dim r As Object
    SKW_TeSlidesOn = InStr(NOT_SLIDES, "|" & LCase$(ruleId) & "|") = 0
    For Each r In SKW_Rows("Rules")
        If LCase$(Fld(r, "id")) = LCase$(ruleId) Then
            If r.Exists("slides") Then SKW_TeSlidesOn = SKW_IsYes(Fld(r, "slides"))
            Exit Function
        End If
    Next
End Function

' ---------------------------------------------------------------------
' The capitals rule
' ---------------------------------------------------------------------
Private Function IsCapWord(ByVal w As String) As Boolean
    If Len(w) < 2 Then Exit Function
    IsCapWord = (w Like "[A-Z]*") And (Mid$(w, 2) = LCase$(Mid$(w, 2))) And Not (Mid$(w, 2) Like "*[!a-z']*")
End Function

Private Function StartsCap(ByVal w As String) As Boolean
    StartsCap = (w Like "[A-Z]*")
End Function

' Word's own dictionary for "an ordinary word" (kept per run).
Private Function Ordinary(ByVal w As String) As Boolean
    Dim k As String
    k = LCase$(w)
    If mSpell Is Nothing Then Set mSpell = CreateObject("Scripting.Dictionary")
    If Not mSpell.Exists(k) Then
        On Error Resume Next
        mSpell(k) = Application.CheckSpelling(k)
        If Err.Number <> 0 Then mSpell(k) = True
        On Error GoTo 0
    End If
    Ordinary = mSpell(k)
End Function

' True when the text before a word ends a sentence or is only a list mark.
Private Function SentenceFirst(ByVal pre As String) As Boolean
    Dim re As Object, c As String
    Do While Len(pre) > 0
        c = Right$(pre, 1)
        If InStr(" " & vbTab & """'([" & ChrW(8220) & ChrW(8216) & ChrW(160), c) > 0 Then pre = Left$(pre, Len(pre) - 1) Else Exit Do
    Loop
    If Len(pre) = 0 Then SentenceFirst = True: Exit Function
    If InStr(".!?:" & ChrW(8212), Right$(pre, 1)) > 0 Then
        ' "Vol." or "e.g." do not end a sentence before a number; a word after them is still checked.
        SentenceFirst = True
        Exit Function
    End If
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "^\s*(\(?[0-9a-zA-Z]{1,3}[.)]|[" & ChrW(8226) & ChrW(9642) & ChrW(8211) & "*-])\s*$"
    If re.Test(pre) Then SentenceFirst = True: Exit Function
    ' After an enumerator such as "(a)" inside a paragraph.
    re.Pattern = "(^|\s)\(?[0-9a-z]{1,3}\)$"
    SentenceFirst = re.Test(pre)
End Function

Private Function PartFollows(ByVal rest As String) As Boolean
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "^\.?[ " & ChrW(160) & "]+([0-9]|[A-Z]([.\-0-9]|\b)|[IVX]+\b)"
    PartFollows = re.Test(rest)
End Function

' A paragraph the rule reads: running text, not a heading, caption, contents, title or table.
Public Function SKW_TeRunning(ByVal p As Object) As Boolean
    Dim nm As String
    On Error Resume Next
    If p.OutlineLevel <> wdOutlineLevelBodyText Then Exit Function
    nm = LCase$(p.Style.NameLocal)
    If nm Like "heading*" Or nm Like "caption*" Or nm Like "toc*" Or nm Like "title*" Or nm Like "subtitle*" Or nm = "table of figures" Then Exit Function
    If p.Range.Information(wdWithInTable) Then Exit Function
    SKW_TeRunning = True
End Function

' Finds the capitals in a range: a Collection of Dictionaries (start, word, words, part). rng: the document's body,
' or the selection for Make lower case here (every capitalized word in it is taken, the rule aside).
Public Function SKW_TeCapitals(ByVal d As Object) As Collection
    Dim out As New Collection, cand As New Collection, re As Object, p As Object, t As String, ms As Object, i As Long
    Dim w As String, pre As String, nxt As String, gapP As String, gapN As String, isName As Boolean, proper As Object, acr As Object
    Dim capMid As Object, lowUse As Object, x As Object, isPart As Boolean, k As String, prevFirst As Boolean, r As Object
    Set proper = SKW_TeProper()
    Set acr = SKW_AcronymList()
    Set capMid = CreateObject("Scripting.Dictionary")
    Set lowUse = CreateObject("Scripting.Dictionary")
    Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    re.Pattern = "[A-Za-z][A-Za-z']*"
    SKW_TeStart d
    For Each p In d.Content.Paragraphs
        t = SKW_TeParaText(p)
        If re.Test(t) Then
            Set ms = re.Execute(t)
            ' Lower-case uses anywhere in the body count against the "always capitalized" exemption.
            For i = 0 To ms.Count - 1
                If ms(i).Value Like "[a-z]*" Then lowUse(LCase$(ms(i).Value)) = 1
            Next
            If SKW_TeRunning(p) Then
                For i = 0 To ms.Count - 1
                    w = ms(i).Value
                    If IsCapWord(w) Then
                        pre = Left$(t, ms(i).FirstIndex)
                        If Not SentenceFirst(pre) Then
                            isPart = InStr(TE_PARTS, "|" & LCase$(w) & "|") > 0
                            nxt = Mid$(t, ms(i).FirstIndex + Len(w) + 1)
                            If isPart And PartFollows(nxt) Then GoTo NextWord
                            isName = False
                            If i > 0 Then
                                gapP = Mid$(t, ms(i - 1).FirstIndex + Len(ms(i - 1).Value) + 1, ms(i).FirstIndex - ms(i - 1).FirstIndex - Len(ms(i - 1).Value))
                                If Gap(gapP) And StartsCap(ms(i - 1).Value) Then
                                    prevFirst = SentenceFirst(Left$(t, ms(i - 1).FirstIndex))
                                    If Not (prevFirst And InStr(TE_LEAD, "|" & LCase$(ms(i - 1).Value) & "|") > 0) Then isName = True
                                End If
                                If Not isName And i > 1 And InStr(TE_SMALL, "|" & LCase$(ms(i - 1).Value) & "|") > 0 Then
                                    If Gap(gapP) And StartsCap(ms(i - 2).Value) And Not SentenceFirst(Left$(t, ms(i - 2).FirstIndex)) Then isName = True
                                End If
                            End If
                            If Not isName And i < ms.Count - 1 Then
                                gapN = Mid$(t, ms(i).FirstIndex + Len(w) + 1, ms(i + 1).FirstIndex - ms(i).FirstIndex - Len(w))
                                If Gap(gapN) And StartsCap(ms(i + 1).Value) Then isName = True
                                If Not isName And i < ms.Count - 2 And InStr(TE_SMALL, "|" & LCase$(ms(i + 1).Value) & "|") > 0 Then
                                    If Gap(gapN) And StartsCap(ms(i + 2).Value) Then isName = True
                                End If
                            End If
                            If isName Then GoTo NextWord
                            If proper.Exists(LCase$(w)) Then GoTo NextWord
                            If acr.Exists(w) Then GoTo NextWord
                            If Not Ordinary(w) Then GoTo NextWord
                            Set r = p.Range.Duplicate
                            If Not SKW_TeSpan(r, p.Range.Start, t, ms(i).FirstIndex, Len(w)) Then GoTo NextWord
                            Set x = CreateObject("Scripting.Dictionary")
                            x("start") = r.Start
                            x("word") = w
                            x("part") = isPart
                            x("words") = Around(t, ms(i).FirstIndex, Len(w))
                            cand.Add x
                            If Not isPart Then capMid(LCase$(w)) = capMid(LCase$(w)) + 1
                        End If
                    End If
NextWord:
                Next
            End If
        End If
    Next
    For Each x In cand
        k = LCase$(x("word"))
        If x("part") Or capMid(k) < 3 Or lowUse.Exists(k) Then out.Add x
    Next
    Set SKW_TeCapitals = out
End Function

Private Function Gap(ByVal g As String) As Boolean
    g = Replace(Replace(g, ChrW(160), " "), " & ", " ")
    Gap = (g = " " Or g = "-")
End Function

Private Function Around(ByVal t As String, ByVal at As Long, ByVal n As Long) As String
    Dim a As Long, s As String
    a = at - 30
    If a < 0 Then a = 0
    s = Mid$(t, a + 1, at - a) & "[" & Mid$(t, at + 1, n) & "]" & Mid$(t, at + n + 1, 30)
    s = Replace(Replace(Replace(Replace(s, vbCr, " "), Chr$(7), " "), Chr$(11), " "), vbTab, " ")
    Around = Trim$(s)
End Function

' One word made lower case as a tracked change with the rule's comment. d.TrackRevisions is on.
Public Sub SKW_TeLower(ByVal d As Object, ByVal st As Long, ByVal w As String)
    Dim r As Object
    Set r = d.Range(st, st + 1)
    r.Text = LCase$(Left$(w, 1))
    Set r = d.Range(st, st + Len(w))
    d.Comments.Add r, TE_RULE_NOTE & " Was: " & w
End Sub

Public Function SKW_FixCapitals(ByVal ask As Boolean) As String
    Dim d As Object, msg As String, hits As Collection, x As Object, i As Long, track As Boolean, lst As String, n As Long
    If Documents.Count = 0 Then SKW_FixCapitals = "Open a document first.": Exit Function
    If Not SKW_TeRuleOn("capitals") Then
        SKW_FixCapitals = "The capitals rule is off for this effort (Stationkeeper: Rules, Writing), so nothing was checked."
        Exit Function
    End If
    Set d = ActiveDocument
    Set mSpell = Nothing
    Application.ScreenUpdating = False
    Set hits = SKW_TeCapitals(d)
    Application.ScreenUpdating = True
    If hits.Count = 0 Then SKW_FixCapitals = "No capitals mid-sentence to make lower case in the body.": Exit Function
    For i = 1 To hits.Count
        If i <= 12 Then lst = lst & vbCr & "  " & hits(i)("words")
    Next
    If hits.Count > 12 Then lst = lst & vbCr & "  and " & (hits.Count - 12) & " more"
    If ask And Not SKW_IsQuiet() Then
        If MsgBox(hits.Count & " capital(s) mid-sentence on words that are not proper nouns:" & lst & vbCr & vbCr & _
            "Make them lower case as tracked changes, each with a comment naming the rule?" & vbCr & _
            "A word that is a name: press No, put the cursor on it and use Add as a Proper Noun.", vbYesNo + vbQuestion, SKW_APP) <> vbYes Then
            SKW_FixCapitals = "Nothing was changed."
            Exit Function
        End If
    End If
    msg = SKW_Begin("Fix capitals", True)
    If Len(msg) > 0 Then SKW_FixCapitals = msg: Exit Function
    track = d.TrackRevisions
    On Error GoTo Fail
    d.TrackRevisions = True
    For i = hits.Count To 1 Step -1
        Set x = hits(i)
        If d.Range(x("start"), x("start") + Len(x("word"))).Text = x("word") Then
            SKW_TeLower d, x("start"), x("word")
            n = n + 1
        End If
    Next
    d.TrackRevisions = track
    SKW_Finish
    SKW_FixCapitals = "Made " & n & " capital(s) lower case as tracked changes, each with a comment naming the rule." & vbCr & _
        "Review > Next to go through them. One Ctrl+Z undoes it all."
    Exit Function
Fail:
    msg = Err.Description
    On Error Resume Next
    d.TrackRevisions = track
    SKW_Finish
    SKW_FixCapitals = "Stopped: " & msg & ". Press Ctrl+Z to undo what was done."
End Function

' The word at the cursor, or the selection's text (trimmed).
Private Function HereRange() As Object
    Dim r As Object
    Set r = Selection.Range.Duplicate
    If r.Start = r.End Then r.Expand wdWord
    Do While r.End > r.Start And InStr(" " & ChrW(160) & vbCr & vbTab & ".,;:!?)""'" & ChrW(8217) & ChrW(8221), Right$(r.Text, 1)) > 0
        r.MoveEnd wdCharacter, -1
    Loop
    Set HereRange = r
End Function

Public Function SKW_MakeLowerCaseHere() As String
    Dim d As Object, r As Object, re As Object, ms As Object, i As Long, msg As String, track As Boolean, n As Long, t As String, done As String
    If Documents.Count = 0 Then SKW_MakeLowerCaseHere = "Open a document first.": Exit Function
    Set d = ActiveDocument
    Set r = HereRange()
    t = r.Text
    Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    re.Pattern = "[A-Za-z][A-Za-z']*"
    Set ms = re.Execute(t)
    For i = 0 To ms.Count - 1
        If IsCapWord(ms(i).Value) Then n = n + 1
    Next
    If n = 0 Then SKW_MakeLowerCaseHere = "Nothing to make lower case here: put the cursor on a word that starts with a capital, or select the words.": Exit Function
    msg = SKW_Begin("Make lower case", True)
    If Len(msg) > 0 Then SKW_MakeLowerCaseHere = msg: Exit Function
    track = d.TrackRevisions
    On Error GoTo Fail
    d.TrackRevisions = True
    n = 0
    For i = ms.Count - 1 To 0 Step -1
        If IsCapWord(ms(i).Value) Then
            SKW_TeLower d, r.Start + ms(i).FirstIndex, ms(i).Value
            done = LCase$(ms(i).Value) & IIf(Len(done) > 0, ", ", "") & done
            n = n + 1
        End If
    Next
    d.TrackRevisions = track
    SKW_Finish
    SKW_MakeLowerCaseHere = "Made lower case as a tracked change: " & done & ". One Ctrl+Z undoes it."
    Exit Function
Fail:
    msg = Err.Description
    On Error Resume Next
    d.TrackRevisions = track
    SKW_Finish
    SKW_MakeLowerCaseHere = "Stopped: " & msg & ". Press Ctrl+Z to undo what was done."
End Function

Public Function SKW_TeQ(ByVal s As String) As String
    Dim i As Long, c As String, o As String
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        Select Case AscW(c)
            Case 34: o = o & "\"""
            Case 92: o = o & "\\"
            Case 0 To 31: o = o & "\u" & Right$("000" & Hex$(AscW(c)), 4)
            Case Else: o = o & c
        End Select
    Next
    SKW_TeQ = """" & o & """"
End Function

Public Function SKW_TeGet(ByVal o As Object, ByVal k As String) As String
    If TypeName(o) <> "Dictionary" Then Exit Function
    If Not o.Exists(k) Then Exit Function
    If IsObject(o(k)) Or IsNull(o(k)) Then Exit Function
    SKW_TeGet = CStr(o(k))
End Function

Public Function SKW_AddAsProperNoun() As String
    Dim w As String, dd As String, p As String, data As Object, a As Variant, s As String, first As Boolean, seen As Boolean
    If Documents.Count = 0 Then SKW_AddAsProperNoun = "Open a document first.": Exit Function
    w = Trim$(HereRange().Text)
    If Len(w) < 2 Or InStr(w, " ") > 0 Or Not (w Like "[A-Z]*") Then
        SKW_AddAsProperNoun = "Put the cursor on one word that starts with a capital (or select it), then run this again."
        Exit Function
    End If
    dd = SKW_XsDataDir(ActiveDocument)
    If Len(dd) = 0 Then
        SKW_AddAsProperNoun = "This document is not in a Stationkeeper effort's folder, and no effort is linked, so there is nowhere to keep the word. Nothing was written."
        Exit Function
    End If
    p = dd & "\" & TE_WORD_FILE
    On Error Resume Next
    If Len(Dir$(p)) > 0 Then Set data = SKW_Json(SKW_ReadUtf8(p))
    On Error GoTo Fail
    s = "{""format"": 1, ""added"": ["
    If Not data Is Nothing Then
        If TypeName(data("added")) = "Collection" Then
            For Each a In data("added")
                If IsObject(a) Then
                    If Len(SKW_TeGet(a, "word")) > 0 Then
                        If StrComp(SKW_TeGet(a, "word"), w, vbTextCompare) = 0 Then seen = True
                        s = s & IIf(first, ", ", "") & "{""word"": " & SKW_TeQ(SKW_TeGet(a, "word")) & ", ""document"": " & SKW_TeQ(SKW_TeGet(a, "document")) & ", ""at"": " & SKW_TeQ(SKW_TeGet(a, "at")) & "}"
                        first = True
                    End If
                End If
            Next
        End If
    End If
    If Not seen Then
        s = s & IIf(first, ", ", "") & "{""word"": " & SKW_TeQ(w) & ", ""document"": " & SKW_TeQ(ActiveDocument.Name) & ", ""at"": " & SKW_TeQ(Format$(Now, "yyyy-mm-dd hh:nn:ss")) & "}"
        s = s & "]}"
        SKW_WriteUtf8 p, s
    End If
    If mAdded Is Nothing Then Set mAdded = CreateObject("Scripting.Dictionary")
    mAdded(LCase$(w)) = 1
    SKW_AddAsProperNoun = w & ": " & IIf(seen, "already", "added") & " as a proper noun. Fix Capitals leaves it alone, and the Stationkeeper app takes it in on its Style Sheet page."
    Exit Function
Fail:
    SKW_AddAsProperNoun = "The word could not be written (" & Err.Description & "). Nothing was changed."
End Function

' Tests: forget the words added in this session.
Public Function SKW_TeForget() As Boolean
    Set mAdded = Nothing
    Set mSpell = Nothing
    SKW_TeForget = True
End Function
