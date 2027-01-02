Attribute VB_Name = "SKW_TeNames"
' =====================================================================
' Stationkeeper Tools: people's names in a document (1.77.0; NC-2 of claude/stationkeeper-technical-editing-direction.md,
' "People's names: spelled right and the same way throughout"; his cards of 2027-01-01). The rules are SKW_NameRules'.
'   SKW_TeNameEdits     every place a person's name is misspelled or written unevenly, for the Technical Edit windows
'   SKW_TnKeep          This Is Right: the name is kept as written, for this effort only (names_right_word.json beside the
'                       effort's data; the app takes it in, marked Added from Macro). Nothing goes to a Global list.
'   CheckPeoplesNames   the Technical Edit window with this row alone
' The right names are the effort's own: the app writes the names on Resumes, Customer contacts, the Response Team and the Author
' List, each with where it is from, and nothing else about a person. With no list, names are compared with each other only.
' Read: the text, tables, captions, notes, text boxes, headers and footers. Not read: customer text marked as such, quotes,
' tables of contents, field codes, hidden words.
' =====================================================================
Option Explicit

Private Const RIGHT_FILE As String = "names_right_word.json"
Private Const BOX As Long = 1000000   ' a text box in a header or footer: its code is its header's and this times its number
Private mKept As Object              ' document and name -> kept as right, when there is no effort to keep it in
Private mPeople As Long              ' how many people the lists named, the last time

' ---------------------------------------------------------------------
' The parts of a document
' ---------------------------------------------------------------------
Private Function HfOf(ByVal d As Object, ByVal sec As Long, ByVal kind As Long) As Object
    Select Case kind
        Case wdPrimaryHeaderStory: Set HfOf = d.Sections(sec).Headers(wdHeaderFooterPrimary)
        Case wdFirstPageHeaderStory: Set HfOf = d.Sections(sec).Headers(wdHeaderFooterFirstPage)
        Case wdEvenPagesHeaderStory: Set HfOf = d.Sections(sec).Headers(wdHeaderFooterEvenPages)
        Case wdPrimaryFooterStory: Set HfOf = d.Sections(sec).Footers(wdHeaderFooterPrimary)
        Case wdFirstPageFooterStory: Set HfOf = d.Sections(sec).Footers(wdHeaderFooterFirstPage)
        Case wdEvenPagesFooterStory: Set HfOf = d.Sections(sec).Footers(wdHeaderFooterEvenPages)
    End Select
End Function

' Each part once: Array(code, range). The code is the story's type, and 100 more for each text box or section after the first;
' a text box in a header or footer has that one's code and BOX more for each box there (1.78.0, D121).
Public Function SKW_TnStories(ByVal d As Object) As Collection
    Dim out As New Collection, r As Object, k As Long, v As Variant, i As Long, hf As Object, has As Object, one As Boolean, b As Object
    Set SKW_TnStories = out
    Set has = CreateObject("Scripting.Dictionary")
    For Each r In SKW_Stories(d)
        Select Case r.StoryType
            Case wdMainTextStory, wdFootnotesStory, wdEndnotesStory: out.Add Array(CLng(r.StoryType), r)
            Case wdTextFrameStory: out.Add Array(wdTextFrameStory + 100 * k, r): k = k + 1
            Case wdPrimaryHeaderStory, wdFirstPageHeaderStory, wdEvenPagesHeaderStory, wdPrimaryFooterStory, wdFirstPageFooterStory, wdEvenPagesFooterStory: has(CLng(r.StoryType)) = 1
        End Select
    Next
    On Error Resume Next
    For Each v In has.Keys
        For i = 1 To d.Sections.Count
            Set hf = Nothing
            Set hf = HfOf(d, i, v)
            one = False
            If Not hf Is Nothing Then
                one = hf.Exists
                If one And i > 1 Then one = Not hf.LinkToPrevious    ' the section before has it
            End If
            If one Then
                out.Add Array(CLng(v) + 100 * (i - 1), hf.Range)
                k = 0
                For Each b In HfBoxes(hf)
                    k = k + 1
                    out.Add Array(CLng(v) + 100 * (i - 1) + BOX * k, b)
                Next
            End If
        Next
    Next
End Function

' The text of each text box anchored in this header or footer, one in a group of shapes too. Word's own list of a document's
' parts has the text boxes of its text, not these.
Private Function HfBoxes(ByVal hf As Object) As Collection
    Dim out As New Collection, sh As Object, g As Object
    Set HfBoxes = out
    On Error Resume Next
    For Each sh In SKW_HfFloats(hf)
        If sh.Type = 6 Then                                     ' msoGroup
            For Each g In sh.GroupItems
                AddBox out, g
            Next
        Else
            AddBox out, sh
        End If
    Next
End Function

Private Sub AddBox(ByVal out As Collection, ByVal sh As Object)
    Dim has As Boolean
    On Error Resume Next
    has = sh.TextFrame.HasText
    If has Then out.Add sh.TextFrame.TextRange
End Sub

' A part of the document by its code.
Public Function SKW_TnStory(ByVal d As Object, ByVal code As Long) As Object
    Dim r As Object, k As Long
    Select Case code Mod 100
        Case wdMainTextStory, wdFootnotesStory, wdEndnotesStory, wdTextFrameStory
            For Each r In SKW_Stories(d)
                If r.StoryType = code Mod 100 Then
                    If k = code \ 100 Then Set SKW_TnStory = r.Duplicate: Exit Function
                    k = k + 1
                End If
            Next
        Case Else
            If code < BOX Then
                Set SKW_TnStory = HfOf(d, code \ 100 + 1, code Mod 100).Range.Duplicate
            Else
                Set SKW_TnStory = HfBoxes(HfOf(d, (code Mod BOX) \ 100 + 1, code Mod 100))(code \ BOX).Duplicate
            End If
    End Select
End Function

' Customer text marked as such, quotes and tables of contents are left as they are.
Private Function LeftAlone(ByVal p As Object) As Boolean
    Dim nm As String
    On Error Resume Next
    nm = LCase$(Replace(Replace(p.Style.NameLocal, " ", ""), "_", ""))
    LeftAlone = (nm Like "toc*") Or (nm Like "tableoffigures*") Or InStr(nm, "customertext") > 0 Or InStr(nm, "quote") > 0
End Function

' t with its hidden words blotted out. from0: where the paragraph starts.
Private Function Shown1(ByVal p As Object, ByVal t As String, ByVal from0 As Long) As String
    Dim w As Object, i As Long, at As Long, h As Long
    h = p.Range.Font.Hidden
    If h = 0 Then Shown1 = t: Exit Function
    If h = -1 Then Exit Function
    For Each w In p.Range.Words
        If w.Font.Hidden <> 0 Then
            For i = 0 To Len(t) - 1
                at = SKW_TeAt(from0, i)
                If at >= w.Start And at < w.End Then Mid$(t, i + 1, 1) = Chr$(1)
            Next
        End If
    Next
    Shown1 = t
End Function

' ---------------------------------------------------------------------
' The lists
' ---------------------------------------------------------------------
Private Function Folder1(ByVal d As Object) As String
    If SKW_TeDeck Is Nothing Then Folder1 = SKW_XsDataDir(d) Else Folder1 = SKW_XsDataDir(SKW_TeDeck)
End Function

Private Function DocKey(ByVal d As Object, ByVal nm As String) As String
    If Not SKW_TeDeck Is Nothing Then Set d = SKW_TeDeck
    DocKey = LCase$(d.FullName) & "|" & nm
End Function

' The names kept as right in Word that the app has not taken in yet (it writes the ones it has in the effort's rules).
Private Function FromWord(ByVal dd As String) As Collection
    Dim out As New Collection, data As Object, a As Variant, p As String, taken As String
    Set FromWord = out
    If Len(dd) = 0 Then Exit Function
    p = dd & "\" & RIGHT_FILE
    taken = SKW_Setting("NamesTakenIn", "")
    On Error Resume Next
    If Len(Dir$(p)) = 0 Then Exit Function
    Set data = SKW_Json(SKW_ReadUtf8(p))
    If data Is Nothing Then Exit Function
    If Val(SKW_TeGet(data, "format")) > 1 Or Not data.Exists("added") Then Exit Function
    If TypeName(data("added")) <> "Collection" Then Exit Function
    For Each a In data("added")
        If IsObject(a) Then
            If Len(SKW_TeGet(a, "name")) > 0 And SKW_TeGet(a, "at") > taken Then out.Add a
        End If
    Next
End Function

Private Function KeptNames(ByVal d As Object) As Collection
    Dim out As New Collection, r As Object, k As Variant, x As Object
    For Each r In SKW_Rows("Names right")
        out.Add r
    Next
    For Each r In FromWord(Folder1(d))
        out.Add r
    Next
    If Not mKept Is Nothing Then
        For Each k In mKept.Keys
            If Left$(k, Len(DocKey(d, ""))) = DocKey(d, "") Then
                Set x = CreateObject("Scripting.Dictionary")
                x("name") = mKept(k)
                out.Add x
            End If
        Next
    End If
    Set KeptNames = out
End Function

' This Is Right: nm is kept as written. d: the document, or the deck. Returns what to say; ok says whether it is kept.
Public Function SKW_TnKeep(ByVal d As Object, ByVal nm As String, ByRef ok As Boolean) As String
    Dim dd As String, p As String, data As Object, a As Variant, s As String, n As Long, k As String
    ok = False
    nm = Trim$(Replace(Replace(SKW_TeOneLine(nm), ChrW(160), " "), ChrW(30), "-"))
    If Len(nm) = 0 Then SKW_TnKeep = "Pick a place first.": Exit Function
    k = SKW_NrKey(nm)
    dd = SKW_XsDataDir(d)
    If Len(dd) = 0 Then
        If mKept Is Nothing Then Set mKept = CreateObject("Scripting.Dictionary")
        mKept(LCase$(d.FullName) & "|" & k) = nm
        ok = True
        SKW_TnKeep = nm & " is kept as written until Word is closed. No effort is linked, so there is nowhere to keep it longer."
        Exit Function
    End If
    p = dd & "\" & RIGHT_FILE
    On Error Resume Next
    If Len(Dir$(p)) > 0 Then
        Set data = SKW_Json(SKW_ReadUtf8(p))
        If data Is Nothing Then SKW_TnKeep = "The effort's list of names kept as right (" & RIGHT_FILE & ") could not be read, so nothing was added. Try again in a moment.": Exit Function
    End If
    On Error GoTo Fail
    s = "{""format"": 1, ""added"": ["
    If Not data Is Nothing Then
        If Val(SKW_TeGet(data, "format")) > 1 Then SKW_TnKeep = "The effort's list of names kept as right was written by a newer version, so nothing was added.": Exit Function
        If data.Exists("added") Then
            If TypeName(data("added")) = "Collection" Then
                For Each a In data("added")
                    If IsObject(a) Then
                        If Len(SKW_TeGet(a, "name")) > 0 And SKW_NrKey(SKW_TeGet(a, "name")) <> k Then
                            s = s & IIf(n > 0, ", ", "") & "{""name"": " & SKW_TeQ(SKW_TeGet(a, "name")) & ", ""document"": " & SKW_TeQ(SKW_TeGet(a, "document")) & ", ""at"": " & SKW_TeQ(SKW_TeGet(a, "at")) & "}"
                            n = n + 1
                        End If
                    End If
                Next
            End If
        End If
    End If
    s = s & IIf(n > 0, ", ", "") & "{""name"": " & SKW_TeQ(nm) & ", ""document"": " & SKW_TeQ(d.Name) & ", ""at"": " & SKW_TeQ(Format$(Now, "yyyy-mm-dd hh:nn:ss")) & "}]}"
    SKW_WriteUtf8 p, s
    ok = True
    SKW_TnKeep = nm & " is kept as right for this effort. The Stationkeeper app shows it on its Style Sheet page."
    Exit Function
Fail:
    SKW_TnKeep = "The name could not be written (" & Err.Description & "). Nothing was changed."
End Function

' ---------------------------------------------------------------------
' The places
' ---------------------------------------------------------------------
' Each place as SKW_TeItem gives it, and pick (places with more than one right spelling: one item for each, with the same
' number), more (not the first item of its place), pair (found by comparing names with each other), nkey and fkey (the
' name as it is and as it would be, compared loosely).
Public Function SKW_TeNameEdits(ByVal d As Object) As Collection
    Dim out As New Collection, st As Variant, p As Object, t As String, n As Long, codes() As Long, starts() As Long, x As Object, r As Object, was As Long, v As Variant, c As Variant
    Dim story As Object, it As Object, picks As Long, first As Boolean, why As String, some As Boolean, hid As Boolean
    Set SKW_TeNameEdits = out
    SKW_TeStart d
    mPeople = SKW_NrStart(SKW_Rows("People"), KeptNames(d), SKW_TeProper())
    ReDim codes(0 To 999): ReDim starts(0 To 999)
    For Each st In SKW_TnStories(d)
        hid = (st(1).Font.Hidden <> 0)
        For Each p In st(1).Paragraphs
            t = SKW_TeParaText(p)
            If Len(t) > 3 Then
                If Not LeftAlone(p) Then
                    If n > UBound(codes) Then ReDim Preserve codes(0 To n * 2): ReDim Preserve starts(0 To n * 2)
                    codes(n) = st(0): starts(n) = p.Range.Start
                    If hid Then t = Shown1(p, t, starts(n))
                    SKW_NrPara n, t
                    n = n + 1
                End If
            End If
        Next
    Next
    was = -1
    For Each x In SKW_NrFind()
        If x("para") <> was Then                           ' its paragraph again, to know where each letter is
            was = x("para")
            Set story = SKW_TnStory(d, codes(was))
            Set r = story.Duplicate
            r.SetRange starts(was), starts(was)
            t = SKW_TeParaText(r.Paragraphs(1))
        End If
        Set r = story.Duplicate
        If SKW_TeSpan(r, starts(was), t, x("at"), Len(x("raw"))) Then
            why = x("why")
            v = Array(x("fix"))
            some = Len(x("choices")) > 0
            If some Then v = Split(x("choices"), "|"): picks = picks + 1
            first = True
            For Each c In v
                If c <> x("raw") Then
                    Set it = SKW_TeItem("names", codes(was), r.Start, x("raw"), CStr(c), SKW_TeAround(t, x("at"), Len(x("raw"))) & "  ->  " & c & IIf(some, " (pick one)", "") & "  (" & Left$(why, Len(why) - 1) & ")", True, _
                        "People's names: " & why)
                    it("pick") = IIf(some, picks, 0): it("more") = Not first: it("pair") = x("pair")
                    it("nkey") = SKW_NrKey(x("raw")): it("fkey") = SKW_NrKey(CStr(c))
                    out.Add it
                    first = False
                End If
            Next
        End If
    Next
End Function

' What the last reading had no list for, or "".
Public Function SKW_TnNote() As String
    If mPeople = 0 Then SKW_TnNote = " There was no list of people to check against, so names were only compared with each other."
End Function

' ---------------------------------------------------------------------
' What the two windows share
' ---------------------------------------------------------------------
Public Function SKW_TnPick(ByVal x As Object) As Long
    If x.Exists("pick") Then SKW_TnPick = x("pick")
End Function

' it's own fields go onto the window's item. Returns 1 when the item is a place, 0 when it is another spelling for one.
Public Function SKW_TnCopy(ByVal it As Object, ByVal x As Object) As Long
    Dim v As Variant
    SKW_TnCopy = 1
    If Not it.Exists("pick") Then Exit Function
    For Each v In Array("pick", "more", "pair", "nkey", "fkey")
        x(v) = it(v)
    Next
    If x("more") Then SKW_TnCopy = 0
End Function

' Places with two right spellings ticked lose both ticks. Returns how many.
Public Function SKW_TnClash(ByVal items As Collection) As Long
    Dim x As Object, n As Object
    Set n = CreateObject("Scripting.Dictionary")
    For Each x In items
        If x("ticked") And SKW_TnPick(x) > 0 Then n(SKW_TnPick(x)) = n(SKW_TnPick(x)) + 1
    Next
    For Each x In items
        If x("ticked") And SKW_TnPick(x) > 0 Then
            If n(SKW_TnPick(x)) > 1 Then x("ticked") = False: n(-SKW_TnPick(x)) = 1
        End If
    Next
    For Each x In items
        If SKW_TnPick(x) > 0 Then
            If n.Exists(-SKW_TnPick(x)) Then SKW_TnClash = SKW_TnClash + 1: n.Remove -SKW_TnPick(x)
        End If
    Next
End Function

Public Function SKW_TnClashWords(ByVal n As Long) As String
    If n > 0 Then SKW_TnClashWords = n & IIf(n = 1, " place had", " places had") & " more than one right spelling ticked and " & IIf(n = 1, "was", "were") & " left: tick one."
End Function

' The end of the line over the names: how many ask for a choice.
Public Function SKW_TnHead(ByVal items As Collection, ByVal kind As String) As String
    Dim x As Object, n As Long
    For Each x In items
        If x("kind") = kind And SKW_TnPick(x) > 0 Then
            If Not x("more") And Not x("gone") Then n = n + 1
        End If
    Next
    If n > 0 Then SKW_TnHead = ". " & n & IIf(n = 1, " has", " have") & " more than one right spelling: tick one; Tick All leaves " & IIf(n = 1, "it", "them")
End Function

' After This Is Right on a name: True for each item that goes, its own places and the ones that were only compared with it.
Public Function SKW_TnGoes(ByVal items As Collection, ByVal nkey As String) As Object
    Dim x As Object, out As Object, groups As Object, i As Long
    Set out = CreateObject("Scripting.Dictionary"): Set groups = CreateObject("Scripting.Dictionary")
    For Each x In items
        i = i + 1
        If x.Exists("nkey") Then
            If x("nkey") = nkey Or (x("pair") And x("fkey") = nkey) Then
                out(i) = 1
                If x("pick") > 0 Then groups(x("pick")) = 1
            End If
        End If
    Next
    i = 0
    For Each x In items
        i = i + 1
        If groups.Exists(SKW_TnPick(x)) Then out(i) = 1
    Next
    Set SKW_TnGoes = out
End Function

' Checks only people's names: misspelled ones, and full names written more than one way, against the names on the effort's Resumes, Customer contacts, Response Team and Author List. It opens the Technical Edit window on that row: tick and press Fix (tracked changes with a comment, one Ctrl+Z puts them back), or This Is Right to keep a name as written for this effort.
Public Sub CheckPeoplesNames()
    SKW_TwOnly "names"
End Sub
