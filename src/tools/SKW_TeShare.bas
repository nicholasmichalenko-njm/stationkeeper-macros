Attribute VB_Name = "SKW_TeShare"
' =====================================================================
' Stationkeeper Tools: what the two Technical Edit windows share (1.72.0): Word's (SKW_TeWindow) and PowerPoint's (SKP_TeWindow).
'   SKW_TeFind        every place the writing rules find in a document. For a deck the document is a hidden one made of its words.
'   SKW_TeDrafts and SKW_TeWriteEntry   the two files the app and the windows share (claude/stationkeeper-column-lists-for-both-tools.md)
' =====================================================================
Option Explicit

Public Const SKW_TE_OPEN As String = "tech_edit_open.json"
Public Const SKW_TE_WORD As String = "tech_edit_word.json"

Public SKW_TeForDeck As Boolean      ' the next Technical Edit window made is the deck's

Private Function Found(ByVal out As Collection, ByVal src As String, ByVal rule As String, ByVal hand As Boolean, ByVal st As Long, ByVal at As Long, ByVal raw As String, _
                       ByVal fixTo As String, ByVal words As String, ByVal tracked As Boolean, ByVal note As String) As Object
    Dim x As Object
    Set x = SKW_TeItem(rule, st, at, raw, fixTo, words, tracked, note)
    x("src") = src: x("hand") = hand: x("sup") = -1
    out.Add x
    Set Found = x
End Function

' Every place the writing rules in use find in d: each a Dictionary (src, rule, hand, st, at, raw, fix, words, tracked, note,
' sup; people's names have more, see SKW_TeNameEdits). only: "names" for those alone. missed grows by the places Word could not point to. Cross-references and Keep Together are not here: only Word has them.
Public Function SKW_TeFind(ByVal d As Object, ByRef missed As Long, Optional ByVal only As String = "") As Collection
    Dim out As New Collection, x As Object, it As Object, ru As Object, r As Object, repl As String, note As String, named As Object, i As Long
    Set SKW_TeFind = out
    Set named = CreateObject("Scripting.Dictionary")       ' the body's letters that are in a name to put right
    If SKW_TeRuleOn("names") Then
        SKW_Status "Checking people's names: 1 of 7"
        For Each it In SKW_TeNameEdits(d)
            Set x = Found(out, "name", "names", False, it("st"), it("at"), it("raw"), it("fix"), it("words"), True, it("note"))
            SKW_TnCopy it, x
            If it("st") = wdMainTextStory Then
                For i = it("at") To it("at") + Len(it("raw")) - 1
                    named(i) = 1
                Next
            End If
        Next
        missed = missed + SKW_TeMissed()
    End If
    If only = "names" Then Exit Function
    SKW_Status "Checking words and marks: 2 of 7"
    For Each it In SKW_TtScan(d)
        Found out, "text", it("rule"), False, it("st"), it("at"), it("raw"), it("fix"), it("words"), it("tracked"), it("note")
    Next
    missed = missed + SKW_TeMissed()
    SKW_Status "Checking dashes, numbers and units: 3 of 7"
    SKW_TfScan d
    For Each it In SKW_TfAll()
        Set x = Found(out, "fix", it("rule"), False, it("st"), it("at"), it("raw"), it("fix"), it("words"), False, "")
        x("sup") = it("sup")
    Next
    missed = missed + SKW_TeMissed()
    SKW_Status "Checking capitals: 4 of 7"
    If SKW_TeRuleOn("capitals") Then
        For Each it In SKW_TeCapitals(d)
            If Not named.Exists(CLng(it("start"))) Then Found out, "caps", "capitals", False, wdMainTextStory, it("start"), it("word"), LCase$(it("word")), it("words") & "  ->  " & LCase$(it("word")), True, ""
        Next
        missed = missed + SKW_TeMissed()
    End If
    SKW_Status "Checking lists: 5 of 7"
    For Each it In SKW_TeListEdits(d)
        Found out, "list", it("rule"), False, wdMainTextStory, it("at"), it("raw"), it("fix"), it("words"), it("tracked"), it("note")
    Next
    missed = missed + SKW_TeMissed()
    SKW_Status "Checking headings: 6 of 7"
    For Each it In SKW_TeHeadEdits(d)
        If Len(it("words")) > 0 Then
            Found out, "head", "heading_case", False, wdMainTextStory, CLng(Split(it("head"), "|")(0)), it("body"), it("want"), it("words"), True, it("note")
        End If
    Next
    missed = missed + SKW_TeMissed()
    SKW_Status "Checking banned phrases: 7 of 7"
    If SKW_TeRuleOn("banned") Then
        For Each ru In SKW_BannedPhrases()
            For Each r In SKW_BpHits(d.Content, ru)
                SKW_BpWords ru, r.Text, repl, note
                If Len(repl) > 0 Then
                    Found out, "ban", "banned", False, wdMainTextStory, r.Start, r.Text, repl, NearBy(r) & "  ->  " & repl, True, note
                Else
                    Found out, "hand", "banned", True, wdMainTextStory, r.Start, r.Text, "", NearBy(r) & "  (" & note & ")", False, ""
                End If
            Next
        Next
    End If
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

' Words compared loosely: straight marks, one kind of dash, one space, no marks that are no letter.
Public Function SKW_TeNorm(ByVal s As String) As String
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
    SKW_TeNorm = LCase$(Trim$(s))
End Function

' Largest first (story, then position).
Public Sub SKW_TeSortDown(arr() As String, ByVal lo As Long, ByVal hi As Long)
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
    If lo < j Then SKW_TeSortDown arr, lo, j
    If i < hi Then SKW_TeSortDown arr, i, hi
End Sub

' ---------------------------------------------------------------------
' The two files
' ---------------------------------------------------------------------
Public Function SKW_TeDrafts(ByVal data1 As String, ByVal file As String, ByRef newer As Boolean) As Object
    Dim data As Object, p As String
    newer = False
    If Len(data1) = 0 Then Exit Function
    p = data1 & "\" & file
    On Error GoTo Done
    If Len(Dir$(p)) = 0 Then Exit Function
    newer = True                                          ' until it reads as this format, it is not ours to write over
    Set data = SKW_Json(SKW_ReadUtf8(p))
    If data Is Nothing Then newer = False: Exit Function  ' damaged: a new one takes its place
    If Val(SKW_TeGet(data, "format")) > 1 Then Exit Function
    newer = False
    If data.Exists("drafts") Then
        If TypeName(data("drafts")) = "Dictionary" Then Set SKW_TeDrafts = data("drafts")
    End If
    Exit Function
Done:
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

' One draft's counts in the windows' file, for the app: no words of the draft, and the other drafts' entries are kept. app1:
' "PowerPoint" for a deck, "" for Word. kinds1: the entries of "kinds", written. False when it could not be written.
Public Function SKW_TeWriteEntry(ByVal data1 As String, ByVal name1 As String, ByVal draft As String, ByVal app1 As String, ByVal kinds1 As String) As Boolean
    Dim drafts As Object, newer As Boolean, s As String, k As Variant, p As String, tmp As String
    If Len(data1) = 0 Then Exit Function
    Set drafts = SKW_TeDrafts(data1, SKW_TE_WORD, newer)
    If newer Then Exit Function
    s = SKW_TeQ(name1) & ": {""draft"": " & SKW_TeQ(draft) & ", ""at"": " & SKW_TeQ(Format$(Now, "yyyy-mm-dd") & "T" & Format$(Now, "hh:nn:ss")) & _
        IIf(Len(app1) > 0, ", ""app"": " & SKW_TeQ(app1), "") & ", ""by"": " & SKW_TeQ(Application.UserName) & ", ""kinds"": [" & kinds1 & "]}"
    If Not drafts Is Nothing Then
        For Each k In drafts.Keys
            If StrComp(CStr(k), name1, vbTextCompare) <> 0 Then s = s & ", " & SKW_TeQ(CStr(k)) & ": " & ToJson(drafts(k))
        Next
    End If
    p = data1 & "\" & SKW_TE_WORD
    tmp = p & ".tmp"
    On Error Resume Next                                  ' a folder that cannot be written: the edit stands, the app is told next time
    SKW_WriteUtf8 tmp, "{""format"": 1, ""drafts"": {" & s & "}}"
    If Err.Number <> 0 Then Exit Function
    If Len(Dir$(p)) > 0 Then Kill p
    If Err.Number = 0 Then Name tmp As p
    SKW_TeWriteEntry = (Err.Number = 0)                   ' the file was held open: the one before stands
End Function
