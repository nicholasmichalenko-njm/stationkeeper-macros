Attribute VB_Name = "SKW_Review"
' =====================================================================
' Stationkeeper Tools: review before the document goes out.
'   PreDeliveryLeftovers     report: comments, tracked changes, hidden text,
'                            highlights, placeholders and file details
'   BannedPhrasesReview      marks banned phrases as tracked changes with a comment naming the rule
' =====================================================================
Option Explicit

Private mStarter As Boolean      ' the phrases read last are the tools' own three: no workbook has any (1.71.0, E30)

' Runs the document's checks in one go and makes one report: leftovers, broken references, tables of contents, styles, fonts, direct formatting, tables, captions, keep with next, breaks, page limits, graphics, typed lists, acronyms and typography. Leave checks out with the DeliveryCheckSkip setting. Changes nothing.
Public Sub DeliveryCheck()
    SKW_Show SKW_DeliveryCheck()
End Sub

' Lists what should not go out with the document: comments, tracked changes, hidden text, highlighting, placeholder text (TBD, XXX, [insert ...]), broken cross-references and the author and company saved in the file. Changes nothing.
Public Sub PreDeliveryLeftovers()
    SKW_Show SKW_PreDeliveryLeftovers()
End Sub

' Finds the Global banned phrases (Banned phrases sheet) in the selection, or the whole body when nothing is selected. Phrases with a replacement are changed as tracked changes; each finding gets a comment with the rule and reason. One Ctrl+Z undoes it all.
Public Sub BannedPhrasesReview()
    SKW_Show SKW_BannedPhrasesReview()
End Sub

Public Function SKW_BannedPhrases() As Collection
    Dim c As New Collection, r As Object, d As Object, v As Variant, st As String
    ' The Stationkeeper app's Phrases sheet first (Phrase, Level, Use instead, Why). Its "Use instead" is advice,
    ' not replacement text, so these phrases are flagged with a comment and never replaced.
    mStarter = False
    For Each r In SKW_WbRows("Phrases")
        If r.Exists("phrase") Then
            ' 1.24.0: a Draft or Retired phrase is not flagged. A blank Status counts as Approved.
            st = ""
            If r.Exists("status") Then st = LCase$(Trim$(r("status")))
            If Len(r("phrase")) > 0 And (Len(st) = 0 Or st = "approved") Then
                Set d = CreateObject("Scripting.Dictionary")
                d("phrase") = r("phrase"): d("replacement") = "": d("match case") = "No": d("whole word") = "Yes"
                d("rule id") = IIf(r.Exists("level"), r("level"), "Banned")
                ' 1.30.0: Banned or Avoid in any letter case is read as the agreed word; anything else stays as written.
                If r.Exists("level") Then
                    If SKW_ChoiceWord("Phrases", "Level", r("level")) <> "?" And Len(r("level")) > 0 Then d("rule id") = SKW_ChoiceWord("Phrases", "Level", r("level"))
                End If
                d("reason") = IIf(r.Exists("why"), r("why"), "")
                If r.Exists("use instead") Then
                    If Len(r("use instead")) > 0 Then d("reason") = d("reason") & IIf(Len(d("reason")) > 0, ". ", "") & "Use instead: " & r("use instead")
                End If
                c.Add d
            End If
        End If
    Next
    If c.Count > 0 Then Set SKW_BannedPhrases = c: Exit Function
    For Each r In SKW_Rows("Banned phrases")
        If r.Exists("phrase") Then
            If Len(r("phrase")) > 0 Then c.Add r
        End If
    Next
    If c.Count = 0 Then
        mStarter = True
        For Each v In Array(Array("utilize", "use", "PL-01", "Plain language"), Array("in order to", "to", "PL-02", "Plain language"), _
                            Array("and/or", "", "PL-03", "Say which you mean"))
            Set d = CreateObject("Scripting.Dictionary")
            d("phrase") = v(0): d("replacement") = v(1): d("rule id") = v(2): d("reason") = v(3)
            d("match case") = "No": d("whole word") = IIf(v(0) = "and/or", "No", "Yes")
            c.Add d
        Next
    End If
    Set SKW_BannedPhrases = c
End Function

Private Function Val2(ByVal d As Object, ByVal k As String) As String
    If d.Exists(k) Then Val2 = d(k)
End Function

' The places of one banned phrase in scope, those in a tracked change left out (1.59.0: the Technical Edit window reads them too).
Public Function SKW_BpHits(ByVal scope As Object, ByVal ru As Object) As Collection
    Dim c As New Collection, r As Object, whole As Boolean
    whole = SKW_IsYes(Val2(ru, "whole word"))
    ' Word matches whole words only for a single word.
    If InStr(ru("phrase"), " ") > 0 Or InStr(ru("phrase"), "/") > 0 Then whole = False
    For Each r In SKW_TextRanges(scope, ru("phrase"), whole, SKW_IsYes(Val2(ru, "match case")))
        If r.Revisions.Count = 0 Then c.Add r
    Next
    Set SKW_BpHits = c
End Function

' What a banned phrase becomes ("" when a person must reword it), and the rule's comment.
Public Sub SKW_BpWords(ByVal ru As Object, ByVal orig As String, ByRef repl As String, ByRef note As String)
    repl = Val2(ru, "replacement")
    note = "Rule " & Val2(ru, "rule id") & IIf(Len(Val2(ru, "reason")) > 0, ": " & Val2(ru, "reason"), "") & "."
    If Len(repl) > 0 And (Left$(orig, 1) Like "[A-Z]") Then repl = UCase$(Left$(repl, 1)) & Mid$(repl, 2)
End Sub

Public Function SKW_BannedPhrasesReview() As String
    Dim d As Object, msg As String, scope As Object, rules As Collection, ru As Object, hits As Collection, r As Object
    Dim track As Boolean, repl As String, orig As String, note As String, nChanged As Long, nFlagged As Long
    Dim where As String
    Set SKW_LastReport = Nothing
    msg = SKW_Begin("Banned phrases", True)
    If Len(msg) > 0 Then SKW_BannedPhrasesReview = msg: Exit Function
    Set d = ActiveDocument
    If Selection.Type <> wdSelectionIP And Len(Selection.Range.Text) > 1 And Selection.StoryType = wdMainTextStory Then
        Set scope = Selection.Range.Duplicate
        where = "the selection"
    Else
        Set scope = d.Content
        where = "the body"
    End If
    Set rules = SKW_BannedPhrases()
    track = d.TrackRevisions
    On Error GoTo Fail
    d.TrackRevisions = True
    For Each ru In rules
        Set hits = SKW_BpHits(scope, ru)
        For Each r In hits
            orig = r.Text
            SKW_BpWords ru, orig, repl, note
            If Len(repl) > 0 Then
                r.Text = repl
                d.Comments.Add r, note & " Was: " & orig
                nChanged = nChanged + 1
            Else
                d.Comments.Add r, note & " Reword """ & orig & """."
                nFlagged = nFlagged + 1
            End If
        Next
    Next
    d.TrackRevisions = track
    SKW_Finish
    SKW_BannedPhrasesReview = "Checked " & where & " against " & rules.Count & " banned phrase(s)" & _
        IIf(mStarter, " (starter list; add yours to the standards workbook)", "") & "." & vbCr & _
        "Changed " & nChanged & " as tracked changes and flagged " & nFlagged & " to reword. Each has a comment naming the rule." & vbCr & _
        "Review > Next to go through them. One Ctrl+Z undoes it all."
    Exit Function
Fail:
    msg = Err.Description
    On Error Resume Next
    d.TrackRevisions = track
    SKW_Finish
    SKW_BannedPhrasesReview = "Stopped: " & msg & ". Press Ctrl+Z to undo what was done."
End Function

Public Function SKW_PreDeliveryLeftovers() As String
    Dim d As Object, msg As String, rows As New Collection, story As Object, st As String, c As Object, rv As Object
    Dim r As Object, ph As Variant, nCom As Long, nRev As Long, nHid As Long, nHi As Long, nPh As Long, n As Long
    Dim showHidden As Boolean, win As Object, propName As Variant, v As String, summary As String
    Dim tag As Variant, nTag As Long, nRef As Long
    Set SKW_LastReport = Nothing
    msg = SKW_Begin("Pre-delivery leftovers", False)
    If Len(msg) > 0 Then SKW_PreDeliveryLeftovers = msg: Exit Function
    Set d = ActiveDocument

    ' Comments
    SKW_Steps d.Comments.Count, "Comment"
    For Each c In d.Comments
        SKW_Step
        nCom = nCom + 1
        If nCom <= 300 Then rows.Add SKW_Row("Comment", "Comment by " & c.Author, "Body", SKW_Page(c.Scope), c.Range.Text)
    Next
    ' Tracked changes, every part of the document
    For Each story In SKW_Stories(d)
        If story.StoryType <> wdCommentsStory Then
            st = SKW_StoryName(story.StoryType)
            SKW_Steps story.Revisions.Count, "Tracked change"
            For Each rv In story.Revisions
                SKW_Step
                nRev = nRev + 1
                If nRev <= 300 Then rows.Add SKW_Row("Tracked change", RevName(rv.Type) & " by " & rv.Author, st, SKW_Page(rv.Range), rv.Range.Text)
            Next
        End If
    Next
    ' Hidden text and highlighting (hidden text is only found while it is shown)
    On Error Resume Next
    Set win = d.ActiveWindow
    On Error GoTo 0
    If Not win Is Nothing Then
        showHidden = win.View.ShowHiddenText
        win.View.ShowHiddenText = True
    End If
    For Each story In SKW_Stories(d)
        If story.StoryType <> wdCommentsStory Then
            st = SKW_StoryName(story.StoryType)
            For Each r In FormatRanges(story, "hidden")
                nHid = nHid + 1
                If nHid <= 300 Then rows.Add SKW_Row("Hidden text", "Text formatted as hidden", st, SKW_Page(r), r.Text)
            Next
            For Each r In FormatRanges(story, "highlight")
                nHi = nHi + 1
                If nHi <= 300 Then rows.Add SKW_Row("Highlight", "Highlighted text", st, SKW_Page(r), r.Text)
            Next
            For Each ph In SKW_Placeholders()
                For Each r In SKW_TextRanges(story, CStr(ph), False, False)
                    nPh = nPh + 1
                    r.Expand wdSentence
                    If nPh <= 300 Then rows.Add SKW_Row("Placeholder", "Contains " & ph, st, SKW_Page(r), r.Text)
                Next
            Next
        End If
    Next
    If Not win Is Nothing Then win.View.ShowHiddenText = showHidden
    For Each tag In SKW_BrokenRefRows(d)                   ' 1.74.0 (D71)
        nRef = nRef + 1
        If nRef <= 300 Then rows.Add tag
    Next
    ' File details
    For Each propName In Array("Author", "Last author", "Company", "Manager")
        v = ""
        On Error Resume Next
        v = Trim$(d.BuiltInDocumentProperties(propName).Value)
        On Error GoTo 0
        If Len(v) > 0 Then rows.Add SKW_Row("File details", propName & " is saved in the file", "File > Info", "", v)
    Next
    n = 0
    On Error Resume Next
    n = d.Variables.Count
    On Error GoTo 0
    If n > 0 Then rows.Add SKW_Row("File details", n & " document variable(s) saved in the file", "Hidden", "", "")
    For Each tag In SKW_TagRows(d)                         ' 1.69.0 (HT-1)
        nTag = nTag + 1
        If nTag <= 300 Then rows.Add tag                   ' 1.75.0 (D116): as the other rows
    Next
    SKW_Finish

    summary = "Comments " & nCom & ", tracked changes " & nRev & ", hidden text " & nHid & ", highlights " & nHi & _
              ", placeholders " & nPh & IIf(nTag > 0, ", Stationkeeper tags " & nTag, "") & IIf(nRef > 0, ", broken cross-references " & nRef, "") & "."
    SKW_Report "Pre-Delivery Leftovers", summary & " Up to 300 of each are listed. Placeholders: " & _
        JoinList(SKW_Placeholders()) & ". Changes nothing.", Array("Rule", "Finding", "Where", "Page", "Text"), rows
    SKW_PreDeliveryLeftovers = summary
End Function

Private Function RevName(ByVal t As Long) As String
    Select Case t
        Case wdRevisionInsert: RevName = "Insertion"
        Case wdRevisionDelete: RevName = "Deletion"
        Case wdRevisionProperty, wdRevisionParagraphProperty, wdRevisionStyle: RevName = "Formatting change"
        Case wdRevisionMovedFrom: RevName = "Moved from"
        Case wdRevisionMovedTo: RevName = "Moved to"
        Case Else: RevName = "Change"
    End Select
End Function

Private Function JoinList(ByVal c As Collection) As String
    Dim v As Variant
    For Each v In c
        JoinList = JoinList & IIf(Len(JoinList) > 0, ", ", "") & v
    Next
End Function

' Ranges with hidden or highlighted formatting in one story.
Private Function FormatRanges(ByVal story As Object, ByVal what As String) As Collection
    Dim c As New Collection, f As Object, lastStart As Long
    Set f = story.Duplicate
    On Error GoTo Done
    With f.Find
        .ClearFormatting
        .Text = ""
        .Format = True
        .Forward = True
        .Wrap = wdFindStop
        If what = "hidden" Then .Font.Hidden = True Else .Highlight = True
    End With
    lastStart = -1
    Do While f.Find.Execute
        If f.Start = lastStart Or f.End <= f.Start Then Exit Do
        lastStart = f.Start
        c.Add f.Duplicate
        If c.Count >= 1000 Or f.End >= story.End Then Exit Do
        f.Collapse wdCollapseEnd
    Loop
Done:
    Set FormatRanges = c
End Function

' ---------------------------------------------------------------------
' The document's checks in one run and one report (1.7.0).
' ---------------------------------------------------------------------
Public Function SKW_DeliveryCheck() As String
    Set SKW_LastReport = Nothing
    If Documents.Count = 0 Then SKW_DeliveryCheck = "Open a document first.": Exit Function
    SKW_DeliveryCheck = SKW_RunSet("Delivery Check", "", Array( _
        "SKW_PreDeliveryLeftovers|Leftovers", "SKW_FindBrokenReferences|Broken references", "SKW_TOCCheck|Tables of contents", _
        "SKW_NonAllowedStyleReport|Styles", "SKW_FontNotAllowed|Fonts", "SKW_DirectFormattingReport|Direct formatting", _
        "SKW_TableStandardsAudit|Tables", "SKW_CaptionAudit|Captions", "SKW_KeepWithNextAudit|Keep with next", _
        "SKW_BreakHygiene|Breaks and spacing", "SKW_PageLimitCounter|Page limits", "SKW_GraphicsAudit|Graphics", _
        "SKW_TypedListsFinder|Typed lists", "SKW_AcronymQuickCheck|Acronyms", "SKW_TypographySweep|Typography"), True)
End Function
