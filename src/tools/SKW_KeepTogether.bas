Attribute VB_Name = "SKW_KeepTogether"
' =====================================================================
' Stationkeeper Tools: Keep Together (1.43.0; TE2 of claude/stationkeeper-technical-editing-direction.md).
' His answers of 2026-12-18: Q3 "Chicago set plus effort lists", Q4 "List, tick, then join", Q7 "plain for marks".
'   KeepTogether    opens a window beside the document that lists the places a line could break where it should not,
'                   in groups (Numbers and units, Initials, Enumerators, Ellipses, Numbered parts, Acronyms with a space
'                   or slash, Document names, Keep together list), each opening to its places with Show. Nothing is
'                   ticked at the start. Tick and press Join: each space becomes a non-breaking space and each slash
'                   gets a no-width non-break after it, as plain edits (not tracked), in one Undo step.
' The body, footnotes and endnotes are read. The lists come from the effort's Keep together list (the Stationkeeper
' app's Style Sheet page: document names, acronyms with a space or slash, the editor's own words), or, with no effort
' linked, the Global Standards workbook's Keep together sheet and the acronym list.
' The window (frmSKWKeep) calls the functions here; the tests call them too.
' =====================================================================
Option Explicit

Private Const GROUPS As String = "unit|init|enum|ell|part|acr|doc|list"
Private Const UNITS As String = "kg|mg|g|lb|lbs|oz|km|cm|mm|nm|m|mi|ft|yd|kW|MW|GW|kWh|W|kV|mV|V|mA|Hz|kHz|MHz|GHz|THz|dB|dBm|dBi|" & _
    "degC|degF|ms|mus|ns|sec|min|hr|hrs|mL|Mbps|Gbps|kbps|bps|KB|MB|GB|TB|PB|psi|kPa|MPa|Pa|kN|lbf|kJ|MJ|J|%|percent|million|billion|trillion"
Private mItems As Collection        ' each a Dictionary: key, grp, kind, text, words, sp (space positions), sl (slash positions), story, page, ticked
Private mStories As Collection      ' the story ranges read, by number
Private mDoc As Object
Private mClaimed As Object          ' "story|position" of each space already in an item
Private mAsked As Object            ' set only while SKW_KtAsked reads
Private mDocs As Collection         ' the effort's words by kind, and the units, for one scan
Private mAcrs As Collection
Private mTerms As Collection
Private mUnits As String

Public Function SKW_KtGroupName(ByVal grp As String) As String
    Select Case grp
        Case "unit": SKW_KtGroupName = "Numbers and units"
        Case "init": SKW_KtGroupName = "Initials"
        Case "enum": SKW_KtGroupName = "Enumerators"
        Case "ell": SKW_KtGroupName = "Ellipses"
        Case "part": SKW_KtGroupName = "Numbered parts"
        Case "acr": SKW_KtGroupName = "Acronyms with a space or slash"
        Case "doc": SKW_KtGroupName = "Document names"
        Case "list": SKW_KtGroupName = "Keep together list"
    End Select
End Function

' The effort's words to keep together, by kind: "Document name", "Acronym", "Term".
Private Function ListOf(ByVal kind As String) As Collection
    Dim c As New Collection, r As Object, t As String, k As String, acr As Object, a As Variant, seen As Object
    Set seen = CreateObject("Scripting.Dictionary")
    For Each r In SKW_Rows("Keep together")
        t = "": k = ""
        If r.Exists("text") Then t = Trim$(r("text"))
        If r.Exists("kind") Then k = Trim$(r("kind"))
        If Len(k) = 0 Then k = "Term"
        If Len(t) > 0 And StrComp(k, kind, vbTextCompare) = 0 And Not seen.Exists(LCase$(t)) Then c.Add t: seen(LCase$(t)) = 1
    Next
    If kind = "Acronym" And Not SKW_FromEffort("Keep together") Then
        Set acr = SKW_AcronymList()
        For Each a In acr.Keys
            t = Trim$(CStr(a))
            If (InStr(t, " ") > 0 Or InStr(t, "/") > 0) And Not seen.Exists(LCase$(t)) Then c.Add t: seen(LCase$(t)) = 1
        Next
    End If
    Set ListOf = c
End Function

Private Function OneLine(ByVal s As String) As String
    s = Replace(Replace(Replace(Replace(Replace(s, vbCr, " "), vbLf, " "), Chr$(11), " "), Chr$(7), " "), vbTab, " ")
    OneLine = Trim$(s)
End Function

Private Function Around(ByVal t As String, ByVal at As Long, ByVal n As Long) As String
    Dim a As Long
    a = at - 25
    If a < 0 Then a = 0
    Around = OneLine(Mid$(t, a + 1, at - a) & "[" & Mid$(t, at + 1, n) & "]" & Mid$(t, at + n + 1, 25))
End Function

' One place: the span at (story, start, length) with the spaces and slashes inside it to join. Skipped when any of its
' spaces is in an item already, when it has nothing to join, or when the document's text there is not what was read.
Private Sub AddPlace(ByVal grp As String, ByVal kind As String, ByVal sIdx As Long, ByVal base As Long, ByVal t As String, _
                     ByVal at As Long, ByVal n As Long)
    Dim i As Long, c As String, sp As String, sl As String, x As Object, r As Object, span As String, v As Variant
    span = Mid$(t, at + 1, n)
    If Not mAsked Is Nothing Then                   ' only asked where the spaces are (SKW_KtAsked)
        For i = 1 To Len(span)
            If Mid$(span, i, 1) = " " Then mAsked(CLng(at + i - 1)) = 1
        Next
        Exit Sub
    End If
    For i = 1 To Len(span)
        c = Mid$(span, i, 1)
        If c = " " Then
            If mClaimed.Exists(sIdx & "|" & SKW_TeAt(base, at + i - 1)) Then Exit Sub
            sp = sp & IIf(Len(sp) > 0, ",", "") & SKW_TeAt(base, at + i - 1)
        ElseIf c = "/" And i < Len(span) Then
            If Mid$(span, i + 1, 1) <> ChrW(8205) Then sl = sl & IIf(Len(sl) > 0, ",", "") & SKW_TeAt(base, at + i - 1)
        End If
    Next
    If Len(sp) = 0 And Len(sl) = 0 Then Exit Sub
    Set r = mStories(sIdx).Duplicate
    If Not SKW_TeSpan(r, base, t, at, n) Then Exit Sub
    For Each v In Split(sp, ",")
        If Len(v) > 0 Then mClaimed(sIdx & "|" & v) = 1
    Next
    Set x = CreateObject("Scripting.Dictionary")
    x("key") = "k" & (mItems.Count + 1)
    x("grp") = grp: x("kind") = kind
    x("text") = OneLine(span)
    x("raw") = span: x("st") = r.StoryType          ' 1.59.0: for the Technical Edit window
    x("words") = Around(t, at, n)
    x("sp") = sp: x("sl") = sl
    x("story") = sIdx: x("at") = r.Start
    x("page") = ""
    x("ticked") = False
    mItems.Add x
End Sub

Private Sub ByPattern(ByVal grp As String, ByVal kind As String, ByVal pat As String, ByVal sIdx As Long, ByVal base As Long, ByVal t As String, _
                      Optional ByVal ignoreCase As Boolean = False)
    Dim re As Object, m As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    re.ignoreCase = ignoreCase
    re.Pattern = pat
    For Each m In re.Execute(t)
        AddPlace grp, kind, sIdx, base, t, m.FirstIndex, Len(m.Value)
    Next
End Sub

Private Sub ByList(ByVal grp As String, ByVal kind As String, ByVal words As Collection, ByVal sIdx As Long, ByVal base As Long, ByVal t As String)
    Dim w As Variant, p As Long, ok As Boolean, a As String, b As String
    For Each w In words
        p = InStr(1, t, w, vbTextCompare)
        Do While p > 0
            ok = True
            If p > 1 Then a = Mid$(t, p - 1, 1): ok = Not (a Like "[A-Za-z0-9]")
            b = Mid$(t, p + Len(w), 1)
            If ok And Len(b) > 0 Then ok = Not (b Like "[A-Za-z0-9]")
            If ok Then AddPlace grp, kind, sIdx, base, t, p - 1, Len(w)
            p = InStr(p + Len(w), t, w, vbTextCompare)
        Loop
    Next
End Sub

Private Function Esc(ByVal s As String) As String
    Dim c As Variant
    For Each c In Array("\", ".", "+", "*", "?", "(", ")", "[", "]", "{", "}", "^", "$", "|")
        s = Replace(s, c, "\" & c)
    Next
    Esc = s
End Function

Private Function IsToc(ByVal p As Object) As Boolean
    On Error Resume Next
    IsToc = LCase$(p.Style.NameLocal) Like "toc*"
End Function

' The effort's words and the units, read once for a scan.
Private Sub Lists()
    Dim v As Variant, uu As String
    Set mDocs = ListOf("Document name")
    Set mAcrs = ListOf("Acronym")
    Set mTerms = ListOf("Term")
    mUnits = ""
    For Each v In Split(UNITS, "|")
        ' Kept as plain letters in this file: the degree sign and micro sign go in here.
        uu = Replace(Replace(Replace(CStr(v), "degC", ChrW(176) & "C"), "degF", ChrW(176) & "F"), "mus", ChrW(181) & "s")
        mUnits = mUnits & IIf(Len(mUnits) > 0, "|", "") & Esc(uu)
    Next
End Sub

' One paragraph's places. The effort's own words first, so a document name keeps its numbers in one place.
Private Sub ReadText(ByVal sIdx As Long, ByVal base As Long, ByVal t As String)
    ByList "doc", "Document name", mDocs, sIdx, base, t
    ByList "acr", "Acronym", mAcrs, sIdx, base, t
    ByList "list", "Keep together", mTerms, sIdx, base, t
    ByPattern "part", "Numbered part", "\b(Section|Volume|Vol\.|Figure|Table|Attachment|Appendix|Exhibit|Chapter) (?:[0-9](?:[\w.\-]*\w)?|[A-Z](?:[.\-][\w.\-]*\w)?\b|[IVX]+\b)", sIdx, base, t
    ByPattern "unit", "Number and unit", "\d(?:[\d,.]*\d)? (?:" & mUnits & ")(?=$|[^A-Za-z0-9])", sIdx, base, t
    ByPattern "init", "Initials", "\b[A-Z]\.(?: [A-Z]\.)+", sIdx, base, t
    ByPattern "enum", "Enumerator", "\((?:[a-z]|[0-9]{1,2}|[ivx]{1,4})\) [^\s.,;:]+", sIdx, base, t
    ByPattern "ell", "Ellipsis", "\. \. \.", sIdx, base, t
End Sub

' Where in a paragraph's text (from 0) a space is asked to hold its words together, whether it does now or not (1.63.0, for
' Clean Up Document, which leaves those non-breaking spaces alone). fresh: reads the effort's words again first.
Public Function SKW_KtAsked(ByVal t As String, ByVal fresh As Boolean) As Object
    If fresh Or mDocs Is Nothing Then Lists
    Set mAsked = CreateObject("Scripting.Dictionary")
    ReadText 0, 0, Replace(t, ChrW(160), " ")
    Set SKW_KtAsked = mAsked
    Set mAsked = Nothing
End Function

' Reads the body, footnotes and endnotes. Returns a line for the window.
Public Function SKW_KtScan() As String
    Dim st As Object, p As Object, t As String, sIdx As Long, base As Long
    If Documents.Count = 0 Then SKW_KtScan = "Open a document first.": Exit Function
    Set mDoc = ActiveDocument
    Set mItems = New Collection
    Set mStories = New Collection
    Set mClaimed = CreateObject("Scripting.Dictionary")
    Set mAsked = Nothing
    Lists
    Application.ScreenUpdating = False
    SKW_TeStart mDoc
    For Each st In SKW_Stories(mDoc)
        If st.StoryType = wdMainTextStory Or st.StoryType = wdFootnotesStory Or st.StoryType = wdEndnotesStory Then
            mStories.Add st
            sIdx = mStories.Count
            For Each p In st.Paragraphs
                t = SKW_TeParaText(p)
                If InStr(t, " ") > 0 Or InStr(t, "/") > 0 Then
                    If Not IsToc(p) Then
                        base = p.Range.Start
                        ReadText sIdx, base, t
                    End If
                End If
            Next
        End If
    Next
    Application.ScreenUpdating = True
    SKW_KtScan = mItems.Count & " place(s) a line could break where it should not."
End Function

' Every place the last scan found (1.59.0), for the Technical Edit window.
Public Function SKW_KtAll() As Collection
    If mItems Is Nothing Then Set mItems = New Collection
    Set SKW_KtAll = mItems
End Function

' One space (kind "s") or slash ("l") at a place of a story kept with what follows it. False when it is not there any more.
Public Function SKW_KtHold(ByVal story As Object, ByVal at As Long, ByVal kind As String) As Boolean
    Dim r As Object
    Set r = story.Duplicate
    r.SetRange at, at + 1
    If kind = "s" Then
        If r.Text <> " " Then Exit Function
        r.Text = ChrW(160)
    Else
        If r.Text <> "/" Then Exit Function
        r.Collapse wdCollapseEnd
        r.InsertAfter ChrW(8205)
    End If
    SKW_KtHold = True
End Function

Private Function GroupCount(ByVal grp As String) As Long
    Dim x As Object
    If mItems Is Nothing Then Exit Function
    For Each x In mItems
        If x("grp") = grp Then GroupCount = GroupCount + 1
    Next
End Function

' The groups the scan found, in order: one "grp|caption|count|state" line each (state: 0 none, 1 some, 2 all ticked).
Public Function SKW_KtGroups() As String
    Dim g As Variant, s As String, n As Long
    For Each g In Split(GROUPS, "|")
        n = GroupCount(CStr(g))
        If n > 0 Then s = s & IIf(Len(s) > 0, vbLf, "") & g & "|" & SKW_KtGroupName(CStr(g)) & " (" & n & ")|" & n & "|" & SKW_KtGroupState(CStr(g))
    Next
    SKW_KtGroups = s
End Function

Public Function SKW_KtGroupState(ByVal grp As String) As Long
    Dim x As Object, n As Long, t As Long
    If mItems Is Nothing Then Exit Function
    For Each x In mItems
        If x("grp") = grp Then
            n = n + 1
            If x("ticked") Then t = t + 1
        End If
    Next
    If t = 0 Then
        SKW_KtGroupState = 0
    ElseIf t = n Then
        SKW_KtGroupState = 2
    Else
        SKW_KtGroupState = 1
    End If
End Function

Private Function PageOf(ByVal x As Object) As String
    Dim r As Object
    If Len(x("page")) = 0 Then
        On Error Resume Next
        Set r = mStories(x("story")).Duplicate
        r.SetRange x("at"), x("at")
        x("page") = SKW_Page(r)
        If Len(x("page")) = 0 Then x("page") = "?"
    End If
    PageOf = x("page")
End Function

' A group's places: one line each, "key|text|page|words|ticked". The page is read when the group is opened.
Public Function SKW_KtItems(ByVal grp As String) As String
    Dim x As Object, s As String
    If mItems Is Nothing Then Exit Function
    For Each x In mItems
        If x("grp") = grp Then
            s = s & IIf(Len(s) > 0, vbLf, "") & x("key") & "|" & Replace(x("text"), "|", "/") & "|" & PageOf(x) & "|" & Replace(x("words"), "|", "/") & "|" & IIf(x("ticked"), "1", "0")
        End If
    Next
    SKW_KtItems = s
End Function

Public Sub SKW_KtTick(ByVal key As String, ByVal onOff As Boolean)
    Dim x As Object
    If mItems Is Nothing Then Exit Sub
    For Each x In mItems
        If x("key") = key Then x("ticked") = onOff
    Next
End Sub

Public Sub SKW_KtTickGroup(ByVal grp As String, ByVal onOff As Boolean)
    Dim x As Object
    If mItems Is Nothing Then Exit Sub
    For Each x In mItems
        If x("grp") = grp Then x("ticked") = onOff
    Next
End Sub

Public Sub SKW_KtTickAll(ByVal onOff As Boolean)
    Dim x As Object
    If mItems Is Nothing Then Exit Sub
    For Each x In mItems
        x("ticked") = onOff
    Next
End Sub

Public Function SKW_KtTickedCount() As Long
    Dim x As Object
    If mItems Is Nothing Then Exit Function
    For Each x In mItems
        If x("ticked") Then SKW_KtTickedCount = SKW_KtTickedCount + 1
    Next
End Function

Private Function ItemOf(ByVal key As String) As Object
    Dim x As Object
    If mItems Is Nothing Then Exit Function
    For Each x In mItems
        If x("key") = key Then Set ItemOf = x: Exit Function
    Next
End Function

Public Function SKW_KtShow(ByVal key As String) As String
    Dim x As Object, r As Object
    Set x = ItemOf(key)
    If x Is Nothing Then SKW_KtShow = "Pick a row first.": Exit Function
    On Error GoTo Fail
    mDoc.Activate
    Set r = mStories(x("story")).Duplicate
    r.SetRange x("at"), x("at") + Len(x("text"))
    r.Select
    SKW_KtShow = "Shown: " & x("text") & " (page " & PageOf(x) & ")."
    Exit Function
Fail:
    SKW_KtShow = "Word could not go to it (" & Err.Description & "). If the document changed, close this window and open it again."
End Function

' ---------------------------------------------------------------------
' Join: the ticked places, as plain edits in one Undo step.
' ---------------------------------------------------------------------
Private Function Sig() As String
    Dim x As Object, s As String
    For Each x In mItems
        s = s & x("grp") & ":" & x("story") & ":" & x("at") & ":" & x("text") & ";"
    Next
    Sig = s
End Function

Public Function SKW_KtJoin() As String
    Dim before As String, keep As Object, x As Object, edits As Collection, e As Variant, p As Variant, msg As String, track As Boolean
    Dim arr() As String, i As Long, nSp As Long, nSl As Long, nPl As Long, per As Object, g As Variant, done As String
    If mItems Is Nothing Or mDoc Is Nothing Then SKW_KtJoin = "Nothing is listed yet.": Exit Function
    If SKW_KtTickedCount() = 0 Then SKW_KtJoin = "Tick what to join first.": Exit Function
    On Error Resume Next
    mDoc.Activate
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        SKW_KtJoin = "The document this list was made for is closed. Close this window and open it again."
        Exit Function
    End If
    On Error GoTo 0
    ' The list must still be the document's: a person can type while the window is open.
    Set keep = CreateObject("Scripting.Dictionary")
    For Each x In mItems
        If x("ticked") Then keep(x("grp") & ":" & x("story") & ":" & x("at") & ":" & x("text")) = 1
    Next
    before = Sig()
    SKW_KtScan
    If Sig() <> before Then
        SKW_KtJoin = "The document changed since the list was made, so it is made again and nothing was joined. Tick and press Join again."
        Exit Function
    End If
    Set per = CreateObject("Scripting.Dictionary")
    Set edits = New Collection
    For Each x In mItems
        If keep.Exists(x("grp") & ":" & x("story") & ":" & x("at") & ":" & x("text")) Then
            x("ticked") = True
            nPl = nPl + 1
            per(x("grp")) = per(x("grp")) + 1
            For Each p In Split(x("sp"), ",")
                If Len(p) > 0 Then edits.Add Format$(x("story"), "000") & Format$(CLng(p), "0000000000") & "s"
            Next
            For Each p In Split(x("sl"), ",")
                If Len(p) > 0 Then edits.Add Format$(x("story"), "000") & Format$(CLng(p), "0000000000") & "l"
            Next
        End If
    Next
    If edits.Count = 0 Then SKW_KtJoin = "Nothing ticked has a space or slash left to join.": Exit Function
    ' From the last back in each story, so earlier places keep their positions.
    ReDim arr(1 To edits.Count)
    For i = 1 To edits.Count
        arr(i) = edits(i)
    Next
    QSortDown arr, 1, UBound(arr)
    msg = SKW_Begin("Keep together", True)
    If Len(msg) > 0 Then SKW_KtJoin = msg: Exit Function
    track = mDoc.TrackRevisions
    On Error GoTo Fail
    mDoc.TrackRevisions = False
    For i = 1 To UBound(arr)
        If SKW_KtHold(mStories(CLng(Left$(arr(i), 3))), CLng(Mid$(arr(i), 4, 10)), Right$(arr(i), 1)) Then
            If Right$(arr(i), 1) = "s" Then nSp = nSp + 1 Else nSl = nSl + 1
        End If
    Next
    mDoc.TrackRevisions = track
    SKW_Finish
    For Each g In Split(GROUPS, "|")
        If per.Exists(CStr(g)) Then done = done & IIf(Len(done) > 0, ", ", "") & SKW_KtGroupName(CStr(g)) & " " & per(CStr(g))
    Next
    SKW_KtJoin = "Joined " & nPl & " place(s): " & done & ". " & nSp & " space(s) made non-breaking" & _
        IIf(nSl > 0, " and " & nSl & " slash(es) kept with the next word", "") & ", as plain edits. One Ctrl+Z puts them back."
    SKW_KtScan
    Exit Function
Fail:
    msg = Err.Description
    On Error Resume Next
    mDoc.TrackRevisions = track
    SKW_Finish
    SKW_KtScan
    SKW_KtJoin = "Word stopped the join (" & msg & "). One Ctrl+Z puts back what was done."
End Function

' Largest first (story, then position).
Private Sub QSortDown(arr() As String, ByVal lo As Long, ByVal hi As Long)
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
    If lo < j Then QSortDown arr, lo, j
    If i < hi Then QSortDown arr, i, hi
End Sub

' ---------------------------------------------------------------------
' The tool
' ---------------------------------------------------------------------

' Lists the places a line could break where it should not (numbers and units, initials, enumerators, ellipses, numbered parts such as Section L.4, acronyms with a space or slash, document names and the effort's keep-together words), each group opening to its places with Show. Tick and press Join: the spaces become non-breaking, as plain edits, and one Ctrl+Z puts them back.
Public Sub KeepTogether()
    If Documents.Count = 0 Then SKW_Say "Open a document first.": Exit Sub
    If SKW_IsQuiet() Then Exit Sub
    SKW_KtScan
    frmSKWKeep.Show vbModeless
End Sub
