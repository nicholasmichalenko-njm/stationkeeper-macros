Attribute VB_Name = "SKW_TeWindow"
' =====================================================================
' Stationkeeper Tools: the Technical Edit window (1.59.0; TW-2 and TW-3 of claude/stationkeeper-technical-editing-direction.md,
' "One Technical Edit window in Word, and where every macro belongs", with Stationkeeper 4.341.0).
' His cards of 2026-12-23: "One Technical Edit window", "Word reports, the app rechecks".
'   TechnicalEdit   opens a window beside the document with one row for each kind of technical edit: how many were found,
'                   how many are fixed, how many are left. A row opens to its places, each with its page, the words around
'                   it and its fix. Nothing is ticked at the start. Tick and press Fix: words are tracked changes with a
'                   comment, marks are plain edits, all in one Undo step.
' The fixes are the ones the separate tools make (Fix Dashes and Numbers, Keep Together, Fix Capitals, Fix List Punctuation,
' Fix Heading Case, Banned Phrases, Apply Cross-reference Fixes) and SKW_TeText's: the same code, the same rules.
' By Hand: what no macro fixes (passive voice, long sentences, voice, claims), from the Stationkeeper app's Copy Review of
' this draft (tech_edit_open.json in the effort's data), found again here by its words, and banned phrases to reword.
' What was found, fixed and left goes back to the app in tech_edit_word.json: counts only, never the document's words.
' Nothing here counts as done in the app: a line is done when Copy Review reads the next draft.
' The window (frmSKWTechEdit) calls the functions here; the tests call them too.
' =====================================================================
Option Explicit

Private Const OPEN_FILE As String = "tech_edit_open.json"
Private Const WORD_FILE As String = "tech_edit_word.json"
Private Const SHOWN As Long = 300
Private Const KINDS As String = "doubled=Doubled words|spaces=Extra spaces|space_punct=Spaces before punctuation|" & _
    "quotes=Quotation marks and apostrophes|feet_inches=Feet and inches|quote_punct=Periods and commas with quotation marks|eg_comma=e.g. and i.e.|us_form=US or U.S.|" & _
    "dash_break=Dashes in a sentence|range_from=Ranges with from or between|range_dash=Number ranges|numbers_small=Numbers one to nine|" & _
    "numbers_large=Numbers 10 and up|serial_comma=Serial commas|capitals=Capitals mid-sentence|heading_case=Heading case|" & _
    "list_lead=Lead-ins to lists|list_caps=First letters of list items|list_punct=End marks of list items|prefix_closed=Prefixes|" & _
    "ly_hyphen=Words ending in -ly|compound_mod=Compounds|unit_symbol=Unit symbols|unit_numeral=Numbers before units|unit_space=Numbers touching their unit|data_rate=Data rates|" & _
    "unit_power=Unit powers|keep_together=Words to keep on one line|banned=Banned phrases|" & _
    "xref_broken=Cross-references with no target|xref_error=Cross-references that show an error|xref_stale=Cross-references with an old number|" & _
    "xref_mismatch=Cross-references to another kind|xref_typed=Cross-references typed by hand|" & _
    "xref_range_ends=Ranges that cannot be right|xref_range=Ranges not linked|xref_range_word=Wording of ranges"

Private mDoc As Object
Private mItems As Collection        ' each a Dictionary: rule, hand, st, at, raw, fix, words, tracked, note, src, page, ticked, gone, x (the source's own)
Private mSeen As Object             ' kind -> the most places seen of it, for this document
Private mNames As Object            ' kind -> its name (a by-hand kind: "rule#")
Private mOrder As Collection        ' the kinds, in the order the window lists them
Private mLeft As Object             ' kind -> places left
Private mText As Object             ' story type -> the text the list was made from
Private mEntry As Object            ' the app's entry for this draft, or Nothing
Private mDraftId As String          ' the draft's id the counts are for
Private mReported As Boolean        ' this document has an entry in Word's report
Private mData As String             ' the effort's data folder, "" with none
Private mMissedN As Long
Private mWhere() As Long            ' the body's paragraphs, for By Hand: where each starts
Private mNorm() As String           ' and its words, compared loosely
Private mParas As Long

' ---------------------------------------------------------------------
' Making the list
' ---------------------------------------------------------------------
Private Function KeyOf(ByVal rule As String, ByVal hand As Boolean) As String
    KeyOf = rule & IIf(hand, "#", "")
End Function

Private Sub AddKind(ByVal k As String, ByVal nm As String)
    If mNames.Exists(k) Then Exit Sub
    mNames(k) = nm
    mOrder.Add k
    mLeft(k) = 0
    If Not mSeen.Exists(k) Then mSeen(k) = 0
End Sub

Private Function KindName(ByVal rule As String) As String
    Dim v As Variant
    For Each v In Split(KINDS, "|")
        If Left$(v, Len(rule) + 1) = rule & "=" Then KindName = Mid$(v, Len(rule) + 2): Exit Function
    Next
    KindName = rule
End Function

Private Function AddItem(ByVal src As String, ByVal rule As String, ByVal hand As Boolean, ByVal st As Long, ByVal at As Long, ByVal raw As String, _
                         ByVal fixTo As String, ByVal words As String, ByVal tracked As Boolean, ByVal note As String) As Object
    Dim x As Object, k As String
    Set x = SKW_TeItem(rule, st, at, raw, fixTo, words, tracked, note)
    k = KeyOf(rule, hand)
    x("kind") = k: x("hand") = hand: x("src") = src
    x("page") = "": x("ticked") = False: x("gone") = False
    mItems.Add x
    mLeft(k) = mLeft(k) + 1
    Set AddItem = x
End Function

' A story of the document by its type.
Private Function StoryOf(ByVal st As Long) As Object
    Dim r As Object
    For Each r In SKW_Stories(mDoc)
        If r.StoryType = st Then Set StoryOf = r.Duplicate: Exit Function
    Next
End Function

Private Sub KeepText()
    Dim st As Object
    Set mText = CreateObject("Scripting.Dictionary")
    For Each st In SKW_TeStories(mDoc)
        If Not mText.Exists(st.StoryType) Then mText(st.StoryType) = st.Text
    Next
End Sub

Private Function TextSame() As Boolean
    Dim st As Object, n As Long, seen As Object
    Set seen = CreateObject("Scripting.Dictionary")
    For Each st In SKW_TeStories(mDoc)
        If Not seen.Exists(st.StoryType) Then
            seen(st.StoryType) = 1
            If Not mText.Exists(st.StoryType) Then Exit Function
            If mText(st.StoryType) <> st.Text Then Exit Function
            n = n + 1
        End If
    Next
    TextSame = (n = mText.Count)
End Function

' Opens the list for the active document. Returns a line for the window, or why it could not.
Public Function SKW_TwOpen() As String
    If Documents.Count = 0 Then SKW_TwOpen = "Open a document first.": Exit Function
    Set mDoc = ActiveDocument
    Set mSeen = CreateObject("Scripting.Dictionary")
    mData = SKW_XsDataDir(mDoc)
    Set mEntry = Nothing
    ReadEntries
    mDraftId = DraftId()
    SKW_TwOpen = Scan()
    If mReported Then WriteReport
End Function

Private Function Scan() As String
    Dim v As Variant, x As Object, it As Object, ru As Object, r As Object, h As Variant, repl As String, note As String, msg As String
    Dim body As String, k As Variant, left1 As Long
    Set mItems = New Collection
    Set mNames = CreateObject("Scripting.Dictionary")
    Set mLeft = CreateObject("Scripting.Dictionary")
    Set mOrder = New Collection
    mMissedN = 0
    mDoc.Activate
    msg = SKW_Begin("Technical edit", False)
    If Len(msg) > 0 Then Scan = msg: Exit Function
    On Error GoTo Fail
    KeepText
    For Each v In Split(KINDS, "|")
        If Left$(v, 5) <> "xref_" Then
            If SKW_TeRuleOn(Split(v, "=")(0)) Then AddKind Split(v, "=")(0), Split(v, "=")(1)
        End If
    Next
    For Each it In SKW_TtScan(mDoc)
        AddItem "text", it("rule"), False, it("st"), it("at"), it("raw"), it("fix"), it("words"), it("tracked"), it("note")
    Next
    mMissedN = mMissedN + SKW_TeMissed()
    SKW_TfScan
    For Each it In SKW_TfAll()
        Set x = AddItem("fix", it("rule"), False, it("st"), it("at"), it("raw"), it("fix"), it("words"), False, "")
        x("sup") = it("sup")
    Next
    mMissedN = mMissedN + SKW_TeMissed()
    If mNames.Exists("keep_together") Then
        SKW_KtScan
        For Each it In SKW_KtAll()
            Set x = AddItem("keep", "keep_together", False, it("st"), it("at"), it("raw"), "", it("words"), False, "")
            x("sp") = it("sp"): x("sl") = it("sl")
        Next
        mMissedN = mMissedN + SKW_TeMissed()
    End If
    If mNames.Exists("capitals") Then
        For Each it In SKW_TeCapitals(mDoc)
            AddItem "caps", "capitals", False, wdMainTextStory, it("start"), it("word"), LCase$(it("word")), it("words") & "  ->  " & LCase$(it("word")), True, ""
        Next
        mMissedN = mMissedN + SKW_TeMissed()
    End If
    For Each it In SKW_TeListEdits(mDoc)
        AddItem "list", it("rule"), False, wdMainTextStory, it("at"), it("raw"), it("fix"), it("words"), it("tracked"), it("note")
    Next
    mMissedN = mMissedN + SKW_TeMissed()
    For Each it In SKW_TeHeadEdits(mDoc)
        If Len(it("words")) > 0 Then
            AddItem "head", "heading_case", False, wdMainTextStory, CLng(Split(it("head"), "|")(0)), it("body"), it("want"), it("words"), True, it("note")
        End If
    Next
    mMissedN = mMissedN + SKW_TeMissed()
    For Each it In SKW_XrFixes(mDoc)
        v = Split(SKW_XrGet(it, "key") & "|", "|")(0)
        If Left$(v, 5) = "xref_" Then
            AddKind v, KindName(v)
            Set r = SKW_XrWaits(mDoc, it)
            If Not r Is Nothing Then
                Set x = AddItem("xref", v, False, r.StoryType, r.Start, r.Text, "", SKW_TeOneLine(Left$(SKW_XrGet(it, "context"), 90)) & "  ->  " & SKW_XrTarget(it), True, "")
                Set x("x") = it
                Set x("r") = r
            End If
        End If
    Next
    If mNames.Exists("banned") Then
        For Each ru In SKW_BannedPhrases()
            For Each r In SKW_BpHits(mDoc.Content, ru)
                SKW_BpWords ru, r.Text, repl, note
                If Len(repl) > 0 Then
                    AddItem "ban", "banned", False, wdMainTextStory, r.Start, r.Text, repl, NearBy(r) & "  ->  " & repl, True, note
                Else
                    AddKind "banned#", "Banned phrases to reword"
                    AddItem "hand", "banned", True, wdMainTextStory, r.Start, r.Text, "", NearBy(r) & "  (" & note & ")", False, ""
                End If
            Next
        Next
    End If
    ByHand
    SKW_Finish
    For Each k In mOrder
        If mLeft(k) > mSeen(k) Then mSeen(k) = mLeft(k)
        left1 = left1 + mLeft(k)
    Next
    Scan = IIf(left1 = 0, "Nothing left to do.", left1 & " place(s) left in " & KindsLeft() & " kind(s). Nothing is ticked.")
    Exit Function
Fail:
    msg = Err.Description
    On Error Resume Next
    SKW_Finish
    Scan = "The document could not be read to its end (" & msg & "), so this list is not complete."
End Function

Private Function KindsLeft() As Long
    Dim k As Variant
    For Each k In mOrder
        If mLeft(k) > 0 Then KindsLeft = KindsLeft + 1
    Next
End Function

Private Function NearBy(ByVal r As Object) As String
    Dim x As Object, a As String, b As String
    On Error Resume Next
    Set x = r.Duplicate
    x.SetRange IIf(r.Start > 25, r.Start - 25, 0), r.Start
    a = x.Text
    x.SetRange r.End, r.End + 25
    If Err.Number = 0 Then b = x.Text
    NearBy = SKW_TeOneLine(a & "[" & r.Text & "]" & b)
End Function

' ---------------------------------------------------------------------
' By Hand: the app's findings, found again by their words
' ---------------------------------------------------------------------
' Words compared loosely: straight marks, one kind of dash, one space, no marks that are no letter.
Private Function Norm(ByVal s As String) As String
    Dim i As Long
    s = Replace(Replace(s, ChrW(8216), "'"), ChrW(8217), "'")
    s = Replace(Replace(s, ChrW(8220), """"), ChrW(8221), """")
    s = Replace(Replace(Replace(Replace(s, ChrW(8211), "-"), ChrW(8212), "-"), ChrW(8209), "-"), ChrW(30), "-")
    s = Replace(Replace(Replace(s, ChrW(160), " "), vbTab, " "), Chr$(11), " ")
    s = Replace(Replace(Replace(s, ChrW(8205), ""), ChrW(173), ""), ChrW(31), "")
    For i = 1 To 14
        If i <> 9 And i <> 11 Then s = Replace(s, ChrW(i), "")
    Next
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    Norm = LCase$(Trim$(s))
End Function

Private Sub ReadParas()
    Dim p As Object
    mParas = 0
    ReDim mWhere(0 To 999)
    ReDim mNorm(0 To 999)
    SKW_TeStart mDoc
    For Each p In mDoc.Paragraphs
        If mParas > UBound(mWhere) Then
            ReDim Preserve mWhere(0 To mParas * 2)
            ReDim Preserve mNorm(0 To mParas * 2)
        End If
        mWhere(mParas) = p.Range.Start
        mNorm(mParas) = Norm(SKW_TeParaText(p))
        mParas = mParas + 1
    Next
End Sub

' The paragraph (from 0) whose words hold what, the one nearest to the app's own number; -1 when none does.
Private Function ParaWith(ByVal what As String, ByVal near1 As Long) As Long
    Dim i As Long, best As Long
    ParaWith = -1
    If Len(what) = 0 Then Exit Function
    best = -1
    For i = 0 To mParas - 1
        If best >= 0 And i - near1 >= Abs(best - near1) Then Exit For
        If InStr(mNorm(i), what) > 0 Then
            If best < 0 Then
                best = i
            ElseIf Abs(i - near1) < Abs(best - near1) Then
                best = i
            End If
        End If
    Next
    ParaWith = best
End Function

Private Function FindPara(ByVal o As Object) As Long
    Dim s As String, hit As String, near1 As Long, i As Long
    s = Norm(SKW_TeGet(o, "sentence")): hit = Norm(SKW_TeGet(o, "hit"))
    near1 = Val(SKW_TeGet(o, "para"))
    i = ParaWith(s, near1)
    If i < 0 And Len(s) > 50 Then
        i = ParaWith(Left$(s, 40), near1)                ' part of it was edited
        If i < 0 Then i = ParaWith(Right$(s, 40), near1)
        If i >= 0 And Len(hit) > 0 Then
            If InStr(mNorm(i), hit) = 0 Then i = -1       ' the words themselves are gone
        End If
    End If
    If i < 0 And Len(s) = 0 Then i = ParaWith(hit, near1)
    FindPara = i
End Function

Private Sub ByHand()
    Dim o As Object, rule As String, i As Long, x As Object, p As Object, t As String, hit As String, at As Long, r As Object, words As String
    If mEntry Is Nothing Then Exit Sub
    If Not mEntry.Exists("open") Then Exit Sub
    If TypeName(mEntry("open")) <> "Collection" Then Exit Sub
    If mEntry("open").Count = 0 Then Exit Sub
    ReadParas
    For Each o In mEntry("open")
        rule = SKW_TeGet(o, "rule")
        If Len(rule) > 0 And SKW_TeRuleOn(rule) Then
            AddKind rule & "#", IIf(Len(SKW_TeGet(o, "title")) > 0, SKW_TeGet(o, "title"), rule)
            hit = SKW_TeGet(o, "hit")
            words = SKW_TeOneLine(Left$(IIf(Len(SKW_TeGet(o, "sentence")) > 0, SKW_TeGet(o, "sentence"), hit), 160))
            If Len(SKW_TeGet(o, "fix")) > 0 Then words = words & "  (" & SKW_TeOneLine(SKW_TeGet(o, "fix")) & ")"
            If Len(SKW_TeGet(o, "sentence")) = 0 And Len(hit) = 0 Then
                AddItem "hand", rule, True, 0, 0, "", "", "Paragraph " & (Val(SKW_TeGet(o, "para")) + 1) & ": see it in Copy Review", False, ""
            Else
                i = FindPara(o)
                If i < 0 Then
                    Set x = AddItem("hand", rule, True, 0, 0, hit, "", "Not in the document any more: " & words, False, "")
                    x("gone") = True
                    mLeft(rule & "#") = mLeft(rule & "#") - 1
                    If mSeen(rule & "#") < 1 Then mSeen(rule & "#") = 1
                Else
                    Set p = mDoc.Range(mWhere(i), mWhere(i)).Paragraphs(1)
                    t = SKW_TeParaText(p)
                    Set r = p.Range.Duplicate
                    at = 0
                    If Len(hit) > 0 Then at = InStr(1, t, hit, vbTextCompare)
                    If at > 0 Then
                        If Not SKW_TeSpan(r, mWhere(i), t, at - 1, Len(hit)) Then Set r = p.Range.Duplicate
                    End If
                    AddItem "hand", rule, True, wdMainTextStory, r.Start, r.Text, "", words, False, ""
                End If
            End If
        End If
    Next
    CountGone
End Sub

' Found holds what the app found, so what is not there any more counts as fixed.
Private Sub CountGone()
    Dim x As Object, n As Object, k As Variant
    Set n = CreateObject("Scripting.Dictionary")
    For Each x In mItems
        If x("hand") And x("src") = "hand" And x("rule") <> "banned" Then n(x("kind")) = n(x("kind")) + 1
    Next
    For Each k In n.Keys
        If n(k) > mSeen(k) Then mSeen(k) = n(k)
    Next
End Sub

' ---------------------------------------------------------------------
' The two files the app and Word share (their shape: claude/stationkeeper-column-lists-for-both-tools.md)
' ---------------------------------------------------------------------
Private Function ReadDrafts(ByVal file As String, ByRef newer As Boolean) As Object
    Dim data As Object, p As String
    newer = False
    If Len(mData) = 0 Then Exit Function
    p = mData & "\" & file
    On Error GoTo Done
    If Len(Dir$(p)) = 0 Then Exit Function
    newer = True                                          ' until it reads as this format, it is not ours to write over
    Set data = SKW_Json(SKW_ReadUtf8(p))
    If data Is Nothing Then newer = False: Exit Function  ' damaged: a new one takes its place
    If Val(SKW_TeGet(data, "format")) > 1 Then Exit Function
    newer = False
    If data.Exists("drafts") Then
        If TypeName(data("drafts")) = "Dictionary" Then Set ReadDrafts = data("drafts")
    End If
    Exit Function
Done:
End Function

Private Sub ReadEntries()
    Dim drafts As Object, k As Variant, newer As Boolean, e As Object, x As Object
    mReported = False
    Set drafts = ReadDrafts(OPEN_FILE, newer)
    If Not drafts Is Nothing Then
        For Each k In drafts.Keys
            If TypeName(drafts(k)) = "Dictionary" Then
                If StrComp(CStr(k), mDoc.Name, vbTextCompare) = 0 Or StrComp(SKW_TeGet(drafts(k), "copy"), mDoc.Name, vbTextCompare) = 0 Then Set mEntry = drafts(k)
            End If
        Next
    End If
    ' What was found before this window was opened, so fixes made last time still count
    Set drafts = ReadDrafts(WORD_FILE, newer)
    If drafts Is Nothing Then Exit Sub
    For Each k In drafts.Keys
        If StrComp(CStr(k), mDoc.Name, vbTextCompare) = 0 And TypeName(drafts(k)) = "Dictionary" Then Set e = drafts(k)
    Next
    If e Is Nothing Then Exit Sub
    mReported = True
    If SKW_TeGet(e, "draft") <> DraftId() Then Exit Sub    ' a later draft in the same file: counted from the start
    If Not e.Exists("kinds") Then Exit Sub
    If TypeName(e("kinds")) <> "Collection" Then Exit Sub
    For Each x In e("kinds")
        If Len(SKW_TeGet(x, "rule")) > 0 Then mSeen(KeyOf(SKW_TeGet(x, "rule"), LCase$(SKW_TeGet(x, "hand")) = "true")) = CLng(Val(SKW_TeGet(x, "found")))
    Next
End Sub

Private Function DraftId() As String
    If Not mEntry Is Nothing Then DraftId = SKW_TeGet(mEntry, "draft")
End Function

' Any value read by SKW_Json, written back.
Private Function ToJson(ByVal v As Variant) As String
    Dim s As String, k As Variant
    If IsObject(v) Then
        If v Is Nothing Then ToJson = "null": Exit Function
        If TypeName(v) = "Dictionary" Then
            For Each k In v.Keys
                s = s & IIf(Len(s) > 0, ", ", "") & SKW_TeQ(CStr(k)) & ": " & ToJson(v(k))
            Next
            ToJson = "{" & s & "}"
        Else
            For Each k In v
                s = s & IIf(Len(s) > 0, ", ", "") & ToJson(k)
            Next
            ToJson = "[" & s & "]"
        End If
        Exit Function
    End If
    Select Case VarType(v)
        Case vbBoolean: ToJson = IIf(v, "true", "false")
        Case vbNull, vbEmpty: ToJson = "null"
        Case vbString: ToJson = SKW_TeQ(CStr(v))
        Case Else: ToJson = Trim$(Str$(v))
    End Select
End Function

' What this window found, fixed and left, for the app. No words of the document. Other drafts' entries are kept.
Private Sub WriteReport()
    Dim drafts As Object, newer As Boolean, s As String, k As Variant, e As String, p As String, tmp As String, f1 As Long, l1 As Long, kinds1 As String
    If Len(mData) = 0 Then Exit Sub
    Set drafts = ReadDrafts(WORD_FILE, newer)
    If newer Then Exit Sub
    For Each k In mOrder
        f1 = mSeen(k): l1 = mLeft(k)
        kinds1 = kinds1 & IIf(Len(kinds1) > 0, ", ", "") & "{""rule"": " & SKW_TeQ(Replace(k, "#", "")) & ", ""found"": " & f1 & ", ""fixed"": " & (f1 - l1) & _
            ", ""left"": " & l1 & ", ""hand"": " & IIf(Right$(k, 1) = "#", "true", "false") & "}"
    Next
    e = SKW_TeQ(mDoc.Name) & ": {""draft"": " & SKW_TeQ(DraftId()) & ", ""at"": " & SKW_TeQ(Format$(Now, "yyyy-mm-dd") & "T" & Format$(Now, "hh:nn:ss")) & _
        ", ""by"": " & SKW_TeQ(Application.UserName) & ", ""kinds"": [" & kinds1 & "]}"
    s = e
    If Not drafts Is Nothing Then
        For Each k In drafts.Keys
            If StrComp(CStr(k), mDoc.Name, vbTextCompare) <> 0 Then s = s & ", " & SKW_TeQ(CStr(k)) & ": " & ToJson(drafts(k))
        Next
    End If
    p = mData & "\" & WORD_FILE
    tmp = p & ".tmp"
    On Error Resume Next                                  ' a folder that cannot be written: the edit stands, the app is told next time
    SKW_WriteUtf8 tmp, "{""format"": 1, ""drafts"": {" & s & "}}"
    If Err.Number <> 0 Then Exit Sub
    If Len(Dir$(p)) > 0 Then Kill p
    Name tmp As p
    mReported = True
End Sub

' ---------------------------------------------------------------------
' What the window shows
' ---------------------------------------------------------------------
' One line each: "kind|name|found|fixed|left|hand" (hand 1 or 0): kinds with something left first, then the rest, then By Hand.
Public Function SKW_TwKinds() As String
    Dim k As Variant, a As String, b As String, c As String, s As String, hand As Boolean
    If mOrder Is Nothing Then Exit Function
    For Each k In mOrder
        hand = Right$(k, 1) = "#"
        s = k & "|" & Replace(mNames(k), "|", "/") & "|" & mSeen(k) & "|" & (mSeen(k) - mLeft(k)) & "|" & mLeft(k) & "|" & IIf(hand, "1", "0") & vbLf
        If hand Then
            c = c & s
        ElseIf mSeen(k) > 0 Then
            a = a & s
        Else
            b = b & s
        End If
    Next
    s = a & b & c
    If Len(s) > 0 Then SKW_TwKinds = Left$(s, Len(s) - 1)
End Function

Private Function PageOf(ByVal x As Object) As String
    Dim r As Object
    If Len(x("page")) = 0 And x("st") > 0 Then
        On Error Resume Next
        Set r = StoryOf(x("st"))
        r.SetRange x("at"), x("at")
        x("page") = SKW_Page(r)
        If Len(x("page")) = 0 Then x("page") = "?"
    End If
    PageOf = x("page")
End Function

' A kind's places, the first 300: "number|page|words and fix|ticked|1 when it can be ticked".
Public Function SKW_TwItems(ByVal kind As String) As String
    Dim x As Object, s As String, i As Long, n As Long
    If mItems Is Nothing Then Exit Function
    For Each x In mItems
        i = i + 1
        If x("kind") = kind Then
            n = n + 1
            If n > SHOWN Then Exit For
            s = s & IIf(n > 1, vbLf, "") & i & "|" & PageOf(x) & "|" & Replace(Replace(x("words"), "|", "/"), vbLf, " ") & "|" & IIf(x("ticked"), "1", "0") & "|" & IIf(x("hand"), "0", "1")
        End If
    Next
    SKW_TwItems = s
End Function

' The line over the open kind's places.
Public Function SKW_TwHead(ByVal kind As String) As String
    Dim x As Object, n As Long
    If mNames Is Nothing Then Exit Function
    If Not mNames.Exists(kind) Then Exit Function
    For Each x In mItems
        If x("kind") = kind And Not x("gone") Then n = n + 1
    Next
    SKW_TwHead = mNames(kind) & ": " & IIf(n = 0, "none left", n & IIf(n = 1, " place", " places"))
    If n > SHOWN Then SKW_TwHead = SKW_TwHead & ", the first " & SHOWN & " shown" & IIf(Right$(kind, 1) = "#", "", "; Tick All ticks every one")
    If Right$(kind, 1) = "#" And n > 0 Then SKW_TwHead = SKW_TwHead & ", to change by hand"
End Function

Public Sub SKW_TwTick(ByVal num As Long, ByVal onOff As Boolean)
    If mItems Is Nothing Then Exit Sub
    If num < 1 Or num > mItems.Count Then Exit Sub
    If Not mItems(num)("hand") Then mItems(num)("ticked") = onOff
End Sub

' Tick All: every place of the kind, or none when all were ticked.
Public Sub SKW_TwTickKind(ByVal kind As String)
    Dim x As Object, allOn As Boolean
    If mItems Is Nothing Then Exit Sub
    allOn = True
    For Each x In mItems
        If x("kind") = kind And Not x("hand") And Not x("ticked") Then allOn = False
    Next
    For Each x In mItems
        If x("kind") = kind And Not x("hand") Then x("ticked") = Not allOn
    Next
End Sub

Public Function SKW_TwTicked() As Long
    Dim x As Object
    If mItems Is Nothing Then Exit Function
    For Each x In mItems
        If x("ticked") Then SKW_TwTicked = SKW_TwTicked + 1
    Next
End Function

Public Function SKW_TwShow(ByVal num As Long) As String
    Dim x As Object, r As Object
    If mItems Is Nothing Then Exit Function
    If num < 1 Or num > mItems.Count Then SKW_TwShow = "Pick a place first.": Exit Function
    Set x = mItems(num)
    If x("gone") Then SKW_TwShow = "Its words are not in the document any more.": Exit Function
    If x("st") = 0 Then SKW_TwShow = "Word cannot point to this one. It is in Copy Review.": Exit Function
    On Error GoTo Fail
    mDoc.Activate
    Set r = StoryOf(x("st"))
    r.SetRange x("at"), x("at") + Len(x("raw"))
    If r.Text <> x("raw") And x("src") <> "xref" Then SKW_TwShow = "The document changed since the list was made. Press Check Again.": Exit Function
    r.Select
    SKW_TwShow = "Shown on page " & PageOf(x) & "."
    Exit Function
Fail:
    SKW_TwShow = "Word could not go to it (" & Err.Description & "). Press Check Again."
End Function

' What was not checked, in plain words: one or more lines.
Public Function SKW_TwNotes() As String
    Dim r As Object, off As Long, s As String, v As Variant, n As Long, some As Boolean
    If mDoc Is Nothing Then Exit Function
    If Len(mData) = 0 Then
        s = "No effort is linked, so passive voice, long sentences, voice and claims were not checked."
    ElseIf mEntry Is Nothing Then
        s = "The Stationkeeper app's Copy Review has not read this document, so passive voice, long sentences, voice and claims were not checked."
    Else
        s = "By Hand is from Copy Review of this draft, " & Left$(SKW_TeGet(mEntry, "reviewed"), 16) & "."
    End If
    For Each r In SKW_Rows("Rules")
        If LCase$(SKW_TeGet(r, "tab")) = "writing" Then
            some = True
            If Len(SKW_TeGet(r, "on")) > 0 And Not SKW_IsYes(SKW_TeGet(r, "on")) Then off = off + 1
        End If
    Next
    If Not some Then
        For Each v In Split(KINDS, "|")
            If Not SKW_TeRuleOn(Split(v, "=")(0)) Then off = off + 1
        Next
    End If
    If off > 0 Then s = s & " " & off & IIf(off = 1, " writing rule is", " writing rules are") & " off on Rules and not checked."
    n = mMissedN
    If n > 0 Then s = s & " Word could not point to " & n & IIf(n = 1, " place", " places") & " (a field or a tracked deletion runs through)."
    SKW_TwNotes = s
End Function

' ---------------------------------------------------------------------
' Fix and Check Again
' ---------------------------------------------------------------------
Private Function DocOpen() As Boolean
    Dim nm As String
    On Error Resume Next
    nm = mDoc.Name
    DocOpen = (Err.Number = 0 And Len(nm) > 0)
End Function

Public Function SKW_TwAgain() As String
    If mDoc Is Nothing Then Exit Function
    If Not DocOpen() Then SKW_TwAgain = "The document this list was made for is closed. Close this window and open it again.": Exit Function
    Set mEntry = Nothing
    ReadEntriesKeep
    SKW_TwAgain = Scan()
    WriteReport
End Function

' The app may have read the draft again meanwhile. What this window has seen so far is kept, unless the draft is another one.
Private Sub ReadEntriesKeep()
    Dim seen As Object, id As String, k As Variant
    Set seen = mSeen
    id = mDraftId
    Set mSeen = CreateObject("Scripting.Dictionary")
    ReadEntries
    If DraftId() = id Then
        For Each k In seen.Keys
            If Not mSeen.Exists(k) Then
                mSeen(k) = seen(k)                         ' reading a key that is not there would add it, with no number
            ElseIf seen(k) > mSeen(k) Then
                mSeen(k) = seen(k)
            End If
        Next
    End If
    mDraftId = DraftId()
End Sub

Private Function FixOne(ByVal x As Object) As Boolean
    Dim r As Object, p As Variant, pg As String, sup As Long
    If x("src") = "keep" Then
        ' marks only, each checked where it stands, from the last back
        mDoc.TrackRevisions = False
        FixOne = Holds(x, "sl", "l")
        If Holds(x, "sp", "s") Then FixOne = True
        Exit Function
    End If
    If x("src") = "xref" Then
        mDoc.TrackRevisions = True
        FixOne = (Len(SKW_XrOne(mDoc, x("x"), pg, x("r"))) = 0)
        Exit Function
    End If
    If x("src") = "head" Then
        FixOne = SKW_TeHeadOne(mDoc, x("at"), x("raw"), x("fix"), x("note"))
        Exit Function
    End If
    Set r = StoryOf(x("st"))
    r.SetRange x("at"), x("at") + Len(x("raw"))
    If x("src") = "caps" Then
        If r.Text <> x("raw") Then Exit Function
        mDoc.TrackRevisions = True
        SKW_TeLower mDoc, x("at"), x("raw")
        FixOne = True
        Exit Function
    End If
    sup = -1
    If x("src") = "fix" Then sup = x("sup")
    FixOne = SKW_TeEdit(mDoc, r, x("raw"), x("fix"), x("tracked"), x("note"), sup)
End Function

Private Function Holds(ByVal x As Object, ByVal which As String, ByVal kind As String) As Boolean
    Dim a As Variant, i As Long
    a = Split(x(which), ",")
    For i = UBound(a) To 0 Step -1
        If SKW_KtHold(StoryOf(x("st")), CLng(a(i)), kind) Then Holds = True
    Next
End Function

Public Function SKW_TwFix() As String
    Dim x As Object, arr() As String, n As Long, i As Long, msg As String, track As Boolean, hidden As Boolean, showing As Boolean, done As Long, was As Long
    Dim marks As Long, words As Long, line1 As String, later As Collection
    If mItems Is Nothing Or mDoc Is Nothing Then SKW_TwFix = "Nothing is listed yet.": Exit Function
    was = SKW_TwTicked()
    If was = 0 Then SKW_TwFix = "Tick what to fix first.": Exit Function
    If Not DocOpen() Then SKW_TwFix = "The document this list was made for is closed. Close this window and open it again.": Exit Function
    mDoc.Activate
    If Not TextSame() Then
        SKW_TwAgain
        SKW_TwFix = "The document changed since the list was made, so it is made again and nothing was fixed. Tick and press Fix again."
        Exit Function
    End If
    Set later = New Collection
    ReDim arr(1 To was)
    i = 0
    For Each x In mItems
        i = i + 1
        If x("ticked") Then
            If x("src") = "xref" Then
                later.Add x                                ' last: each holds its own place while the words around it change
            Else
                n = n + 1
                arr(n) = Format$(x("st"), "000") & Format$(x("at"), "0000000000") & "|" & i
            End If
        End If
    Next
    msg = SKW_Begin("Technical edit", True)
    If Len(msg) > 0 Then SKW_TwFix = msg: Exit Function
    track = mDoc.TrackRevisions
    On Error GoTo Fail
    SKW_Steps was, "Place"
    If n > 0 Then
        ReDim Preserve arr(1 To n)
        SortDown arr, 1, n
        For i = 1 To n
            SKW_Step
            Set x = mItems(CLng(Split(arr(i), "|")(1)))
            If FixOne(x) Then
                done = done + 1
                If x("tracked") Then words = words + 1 Else marks = marks + 1
            End If
        Next
    End If
    If later.Count > 0 Then
        hidden = mDoc.Bookmarks.ShowHidden
        showing = True
        mDoc.Bookmarks.ShowHidden = True
        For Each x In later
            SKW_Step
            If FixOne(x) Then done = done + 1: words = words + 1
        Next
        mDoc.Bookmarks.ShowHidden = hidden
    End If
    mDoc.TrackRevisions = track
    SKW_Finish
    line1 = "Fixed " & done & " of " & was & ": " & words & " tracked, " & marks & " plain. One Ctrl+Z puts them back."
    If done < was Then line1 = line1 & " The rest stand too close to another fix, or changed; press Fix on them next."
    SKW_TwAgain
    SKW_TwFix = line1
    Exit Function
Fail:
    msg = Err.Description
    On Error Resume Next
    mDoc.TrackRevisions = track
    If showing Then mDoc.Bookmarks.ShowHidden = hidden
    SKW_Finish
    SKW_TwAgain
    SKW_TwFix = "Word stopped the fix (" & msg & "). One Ctrl+Z puts back what was done."
End Function

' Largest first (story, then position).
Private Sub SortDown(arr() As String, ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long, piv As String, tmp As String
    If lo >= hi Then Exit Sub
    i = lo: j = hi
    piv = arr((lo + hi) \ 2)
    Do While i <= j
        Do While arr(i) > piv: i = i + 1: Loop
        Do While arr(j) < piv: j = j - 1: Loop
        If i <= j Then
            tmp = arr(i): arr(i) = arr(j): arr(j) = tmp
            i = i + 1: j = j - 1
        End If
    Loop
    If lo < j Then SortDown arr, lo, j
    If i < hi Then SortDown arr, i, hi
End Sub

' ---------------------------------------------------------------------
' The tool
' ---------------------------------------------------------------------

' One window for the whole technical edit: a row for each kind of edit with how many were found, fixed and left (quotation marks, spaces, dashes, numbers, capitals, lists, headings, units, words to keep together, banned phrases, cross-references), each opening to its places with Show, and a By Hand part for what no macro fixes. Tick and press Fix: words are tracked changes with a comment, marks are plain edits, and one Ctrl+Z puts them all back.
Public Sub TechnicalEdit()
    Dim msg As String
    If Documents.Count = 0 Then SKW_Say "Open a document first.": Exit Sub
    msg = SKW_TwOpen()
    If Len(SKW_TwKinds()) = 0 Then SKW_Say msg: Exit Sub      ' protected, or no rule is on
    If SKW_IsQuiet() Then Exit Sub
    frmSKWTechEdit.Reload msg
    frmSKWTechEdit.Show vbModeless
End Sub
