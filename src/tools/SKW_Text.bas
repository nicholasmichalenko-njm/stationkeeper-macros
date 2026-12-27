Attribute VB_Name = "SKW_Text"
' =====================================================================
' Stationkeeper Tools: text and proofing.
'   TypographySweep          report: double spaces, straight quotes, double hyphens and more
'   LoadTeamDictionaries     adds the Global custom dictionaries to Word
' =====================================================================
Option Explicit

' Lists typing slips: double spaces, a space before punctuation, straight quotes, double hyphens and spaced hyphens used as dashes, three dots instead of an ellipsis, and spaces at the end of a paragraph. Changes nothing.
Public Sub TypographySweep()
    SKW_Show SKW_TypographySweep()
End Sub

' Adds the Global custom dictionaries (Dictionaries sheet of the standards workbook) to Word's list on this PC, so Global words are not marked as misspelled. Changes Word's settings, not the document.
Public Sub LoadTeamDictionaries()
    SKW_Say SKW_LoadTeamDictionaries()
End Sub

' ---------------------------------------------------------------------
Public Function SKW_TypographySweep() As String
    Dim d As Object, msg As String, rows As New Collection, rules As Variant, ru As Variant, r As Object, n As Long, x As Object
    Dim summary As String, story As Object, it As Object, per As Object, more As Object, nm As String, fnd As String, k As Variant
    Dim had As Object, tracked As Boolean, missed As Long
    Set per = CreateObject("Scripting.Dictionary")
    Set more = CreateObject("Scripting.Dictionary")
    Set SKW_LastReport = Nothing
    msg = SKW_Begin("Typography sweep", False)
    If Len(msg) > 0 Then SKW_TypographySweep = msg: Exit Function
    Set d = ActiveDocument
    ' find text, wildcards, name, finding, True when the scan above reads it in the body and notes (so: text boxes only)
    rules = Array( _
        Array("[! ][ ]{2,}[! ]", True, "Double space", "Two or more spaces between words", True), _
        Array("""", False, "Straight quote", "Straight double quote (use curly quotes)", True), _
        Array(" [,.;:\?\!\)]", True, "Space before punctuation", "A space before punctuation", False), _
        Array("--", False, "Double hyphen", "Two hyphens (use an en or em dash)", False), _
        Array(" - ", False, "Spaced hyphen", "A hyphen with spaces (use an en dash)", False), _
        Array("...", False, "Three dots", "Three dots (use an ellipsis)", False), _
        Array("[ ]{1,}^13", True, "Space at paragraph end", "Space before the paragraph mark", False))
    ' 1.59.0: double spaces and quotation marks from the Technical Edit window's own scan, so the two agree. A space before
    ' punctuation stays the sweep's own: it also lists one with no space after ("here ,and"), which the window leaves alone
    ' 1.71.0 (E29): in a document with tracked changes Word can put a place elsewhere than the scan counts it, and the scan then
    ' leaves it out; Word's own Find looks for double spaces there too, and what was left out is said.
    Set had = CreateObject("Scripting.Dictionary")
    On Error Resume Next
    tracked = d.Revisions.Count > 0
    On Error GoTo 0
    For Each it In SKW_TtScan(d, "spaces|quotes")
        had(it("rule") & "|" & it("st") & "|" & it("at")) = True
        Set r = StoryOf(d, it("st"))
        r.SetRange it("at"), it("at") + Len(it("raw"))
        Select Case it("rule")
            Case "spaces": nm = "Double space": fnd = "Two or more spaces between words"
            Case Else
                nm = IIf(AscW(it("raw")) = 34 Or AscW(it("raw")) = 39, "Straight quote", "Quotation mark")
                fnd = "A quotation mark or apostrophe another way than Rules says (" & SKW_TeRuleValue("quotes", "Smart") & ")"
        End Select
        per(nm) = per(nm) + 1
        If per(nm) <= 500 Then
            Set x = r.Duplicate
            x.MoveStart wdCharacter, -25
            x.MoveEnd wdCharacter, 25
            rows.Add SKW_Row(nm, fnd, SKW_StoryName(it("st")), SKW_Page(r), Replace(x.Text, " ", ChrW(183)))
        End If
    Next
    missed = SKW_TeMissed()
    For Each story In SKW_Stories(d)
        If story.StoryType = wdMainTextStory Or story.StoryType = wdFootnotesStory Or story.StoryType = wdEndnotesStory Or story.StoryType = wdTextFrameStory Then
            For Each ru In rules
                If ru(4) And story.StoryType <> wdTextFrameStory And Not (tracked And ru(2) = "Double space") Then GoTo NextRule
                n = 0
                For Each r In SKW_TextRanges(story, CStr(ru(0)), False, False, CBool(ru(1)), 500)
                    If ru(2) = "Double space" Then
                        If had.Exists("spaces|" & story.StoryType & "|" & (r.Start + 1)) Then GoTo NextPlace
                    End If
                    n = n + 1
                    Set x = r.Duplicate
                    x.MoveStart wdCharacter, -25
                    x.MoveEnd wdCharacter, 25
                    rows.Add SKW_Row(ru(2), ru(3), SKW_StoryName(story.StoryType), SKW_Page(r), Replace(x.Text, " ", ChrW(183)))
NextPlace:
                Next
                If n > 0 Then per(ru(2)) = per(ru(2)) + n
                If n >= 500 Then more(ru(2)) = "+"             ' the search stops at 500 in one part of the document
NextRule:
            Next
        End If
    Next
    SKW_Finish
    For Each k In per.Keys
        summary = summary & k & " " & per(k) & more(k) & ", "
    Next
    If Len(summary) = 0 Then summary = "Nothing found." Else summary = Left$(summary, Len(summary) - 2) & "."
    If missed > 0 And tracked Then fnd = " " & missed & " more run through a tracked change or a field and are not listed; accept or reject the changes and run it again." Else fnd = ""
    SKW_Report "Typography Sweep", summary & fnd & " In the Text column a middle dot stands for each space. Changes nothing.", _
        Array("Rule", "Finding", "Where", "Page", "Text"), rows
    SKW_TypographySweep = summary
End Function

Private Function StoryOf(ByVal d As Object, ByVal st As Long) As Object
    Dim r As Object
    For Each r In SKW_Stories(d)
        If r.StoryType = st Then Set StoryOf = r.Duplicate: Exit Function
    Next
End Function

Public Function SKW_LoadTeamDictionaries() As String
    Dim p As Variant, added As Long, had As Long, missing As String, cd As Object, found As Boolean, list As Collection
    Set list = SKW_Column("Dictionaries", "Path")
    If list.Count = 0 Then
        SKW_LoadTeamDictionaries = "The standards workbook lists no dictionaries. Add their full paths on the Dictionaries sheet."
        Exit Function
    End If
    For Each p In list
        If Len(Dir$(p)) = 0 Then
            missing = missing & vbCr & "  " & p
        Else
            found = False
            For Each cd In Application.CustomDictionaries
                If LCase$(cd.Path & "\" & cd.Name) = LCase$(p) Then found = True: Exit For
            Next
            If found Then
                had = had + 1
            Else
                On Error Resume Next
                Application.CustomDictionaries.Add p
                If Err.Number = 0 Then added = added + 1 Else missing = missing & vbCr & "  " & p & " (" & Err.Description & ")"
                Err.Clear
                On Error GoTo 0
            End If
        End If
    Next
    SKW_LoadTeamDictionaries = "Global dictionaries: " & added & " added, " & had & " already in Word." & _
        IIf(Len(missing) > 0, vbCr & "Not found or not added:" & missing, "") & vbCr & _
        "Word checks spelling against them from now on, on this PC. (File > Options > Proofing > Custom Dictionaries lists them.)"
End Function

Private Function SentenceOf(ByVal r As Object) As String
    Dim x As Object
    On Error Resume Next
    Set x = r.Duplicate
    x.Expand wdSentence
    SentenceOf = x.Text
End Function
