Attribute VB_Name = "SKW_TeText"
' =====================================================================
' Stationkeeper Tools: the technical edit's text rules (1.59.0; TW-1 of claude/stationkeeper-technical-editing-direction.md,
' "One Technical Edit window in Word, and where every macro belongs", with Stationkeeper 4.339.0).
' His cards of 2026-12-23: "One Technical Edit window", "Word reports, the app rechecks".
' What no macro fixed before: quotation marks and apostrophes, doubled words, extra spaces, a space before punctuation,
' the serial comma, and numbers one to nine and 10 and up. The same rules as the app (techquotes.py and techedit.review:
' change both). The Technical Edit window (SKW_TeWindow) fixes them; Typography Sweep reports from the same scan.
'   SKW_TeParaText, SKW_TeSpan   a paragraph's text as it reads (no field codes, no tracked deletions) and where each
'                                letter of it is in the document. Every technical edit scan reads through these, so a
'                                place after a cross-reference in its paragraph is found where it is.
'   SKW_TtScan                   the places, each a Dictionary: rule, st (story type), at, raw, fix, words, tracked, note
'   SKW_TeEdit                   one change: only the letters that differ, tracked with its comment or plain
' The body, footnotes and endnotes are read; tables of contents are left alone. Hidden text is never changed.
' =====================================================================
Option Explicit

Public Const SKW_TT_RULES As String = "doubled|spaces|space_punct|feet_inches|quotes|serial_comma|numbers_small|numbers_large|unit_space"
Private Const T_UNITS As String = "kg|km|cm|mm|nm|um|m|g|mg|lb|lbs|ft|in|V|mV|kV|W|kW|MW|A|mA|Hz|kHz|MHz|GHz|dB|dBW|dBm|s|ms|us|min|hr|h|K|Mbps|Gbps|kbps|MB|GB|TB|N|Pa|kPa|psi"
Private Const T_LABEL As String = "(Figure|Table|Exhibit|Section|Volume|Appendix|Attachment|page|para|p\.|No\.|Rev|Phase|Step|Level|Tier|Option|CLIN|Item)\s*$"
Private Const T_SMALL As String = "one|two|three|four|five|six|seven|eight|nine"
Private Const T_TENS As String = "ten|eleven|twelve|thirteen|fourteen|fifteen|sixteen|seventeen|eighteen|nineteen|twenty|thirty|forty|fifty|sixty|seventy|eighty|ninety"
Private Const T_BIG As String = "hundred|thousand|million|billion"
Private Const T_NUM As String = "\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?"

Private mMap() As Long            ' where each letter of the paragraph last read is, when mMapOn
Private mMapN As Long
Private mMapOn As Boolean
Private mTracked As Boolean       ' the document has tracked changes
Private mMissed As Long           ' places Word could not point to, since SKW_TeStart

' ---------------------------------------------------------------------
' Reading
' ---------------------------------------------------------------------
' \s is any space, the non-breaking one too, as in the app (VBScript's own leaves it out). Never write \s inside [ ] here.
Public Function SKW_TeRx(ByVal pat As String, Optional ByVal ic As Boolean = False) As Object
    Dim r As Object
    Set r = CreateObject("VBScript.RegExp")
    r.Global = True
    r.ignoreCase = ic
    r.Pattern = Replace(pat, "\s", "[\s" & ChrW(160) & "]")
    Set SKW_TeRx = r
End Function

' Before a scan: whether the document has tracked changes, and no place missed yet.
Public Sub SKW_TeStart(ByVal d As Object)
    mMapOn = False
    mMissed = 0
    mTracked = True
    On Error Resume Next
    mTracked = d.Revisions.Count > 0
End Sub

Public Function SKW_TeMissed() As Long
    SKW_TeMissed = mMissed
End Function

' The paragraph's text as it reads. A field's code and words deleted as a tracked change are left out; where a letter is
' in the document then comes from SKW_TeAt and SKW_TeSpan, for the paragraph read last.
Public Function SKW_TeParaText(ByVal p As Object) As String
    Dim r As Object, rr As Object, x As Object, t As String, raw As String, out As String, c As String, st As String
    Dim span As Long, i As Long, k As Long, n As Long, nDel As Long, nMark As Long, gone() As Byte, skipDel As Boolean, tracked As Boolean
    mMapOn = False
    Set r = p.Range
    t = r.Text
    SKW_TeParaText = t
    span = r.End - r.Start
    k = Len(t)
    If Right$(t, 1) = Chr$(7) Then k = k - 1             ' a table cell's end is two letters in one place
    tracked = mTracked
    If Not tracked Then tracked = (r.StoryType > 3)       ' the document does not count the changes in a header's text box (1.78.0)
    If k = span Then
        If Not tracked Then Exit Function
        If r.Revisions.Count = 0 Then Exit Function
    End If
    If span < 1 Then Exit Function
    On Error GoTo Plain
    Set rr = r.Duplicate
    rr.TextRetrievalMode.IncludeFieldCodes = True
    rr.TextRetrievalMode.IncludeHiddenText = True
    raw = rr.Text
    If Right$(raw, 1) = Chr$(7) Then raw = Left$(raw, Len(raw) - 1)
    ReDim gone(0 To span)
    If tracked Then
        For Each x In r.Revisions
            If x.Type = wdRevisionDelete Or x.Type = wdRevisionMovedFrom Then Mark gone, x.Range.Start - r.Start, x.Range.End - r.Start - 1, span, 1
        Next
    End If
    MarkOwn r, gone, span
    Tally gone, span, nDel, nMark
    i = span - nMark - Len(raw)                          ' places with no letter that nothing above explains
    If i <> 0 Then
        If i <> nDel Or Floats(r) > 0 Then
            NoLetter rr, gone, span
            Tally gone, span, nDel, nMark
        End If
    End If
    If Len(raw) = span - nMark Then
        skipDel = False
    ElseIf Len(raw) = span - nMark - nDel Then
        skipDel = True                                   ' the view hides the deleted words, so the text has none
    Else
        Exit Function                                    ' not as expected: read as before, each place checked when used
    End If
    ReDim mMap(0 To span)
    k = 0
    out = Space$(span)
    For i = 0 To span - 1
        If gone(i) = 2 Or (gone(i) = 1 And skipDel) Then
            ' in no text
        Else
            k = k + 1
            c = Mid$(raw, k, 1)
            Select Case AscW(c)
                Case 19: st = st & "c"
                Case 20: If Len(st) > 0 Then st = Left$(st, Len(st) - 1) & "r"
                Case 21: If Len(st) > 0 Then st = Left$(st, Len(st) - 1)
                Case Else
                    If gone(i) = 0 And InStr(st, "c") = 0 Then
                        n = n + 1
                        Mid$(out, n, 1) = c
                        mMap(n - 1) = r.Start + i
                    End If
            End Select
        End If
    Next
    mMapN = n
    mMapOn = True
    SKW_TeParaText = Left$(out, n)
    Exit Function
Plain:
    mMapOn = False
    SKW_TeParaText = t
End Function

' The places of content controls' ends and comments' marks. A text box in a header has neither, and Word may refuse to say so or
' give the document's own: only what is in r counts, and a refusal leaves the rest of the reading as it is (1.78.0).
Private Sub MarkOwn(ByVal r As Object, gone() As Byte, ByVal span As Long)
    Dim x As Object, here As Boolean
    On Error Resume Next
    For Each x In r.ContentControls                      ' its two ends take a place each and are in no text
        If x.Range.StoryType = r.StoryType Then
            Mark gone, x.Range.Start - 1 - r.Start, x.Range.Start - 1 - r.Start, span, 2
            Mark gone, x.Range.End - r.Start, x.Range.End - r.Start, span, 2
        End If
    Next
    For Each x In r.Comments                             ' so does each comment's mark, after its words (1.77.0)
        here = False
        here = x.Reference.InRange(r)
        If here Then Mark gone, x.Reference.Start - r.Start, x.Reference.End - r.Start - 1, span, 2
    Next
End Sub

Private Sub Tally(gone() As Byte, ByVal span As Long, ByRef nDel As Long, ByRef nMark As Long)
    Dim i As Long
    nDel = 0: nMark = 0
    For i = 0 To span - 1
        If gone(i) = 1 Then nDel = nDel + 1
        If gone(i) = 2 Then nMark = nMark + 1
    Next
End Sub

Private Function Floats(ByVal r As Object) As Long
    On Error Resume Next
    Floats = r.ShapeRange.Count
End Function

' The places in r that are in no text. A floating picture or text box takes one where it is anchored, and Word's own count of
' letters leaves it out, so every letter after it was looked for one place too early (1.78.0).
Private Sub NoLetter(ByVal r As Object, gone() As Byte, ByVal span As Long)
    Dim q As Object, i As Long, c As String
    On Error Resume Next
    For i = 0 To span - 1
        If gone(i) <> 2 Then
            Set q = r.Duplicate
            q.SetRange r.Start + i, r.Start + i + 1
            q.TextRetrievalMode.IncludeFieldCodes = True
            q.TextRetrievalMode.IncludeHiddenText = True
            c = "?"
            If q.End - q.Start = 1 Then c = q.Text       ' wider when Word takes in a whole field: not one place
            If Len(c) = 0 Then gone(i) = 2
        End If
    Next
End Sub

Private Sub Mark(gone() As Byte, ByVal a As Long, ByVal b As Long, ByVal span As Long, ByVal how As Byte)
    Dim i As Long
    If a < 0 Then a = 0
    If b > span - 1 Then b = span - 1
    For i = a To b
        gone(i) = how
    Next
End Sub

' Where letter i (from 0) of the paragraph read last is in the document. base: the paragraph's start.
Public Function SKW_TeAt(ByVal base As Long, ByVal i As Long) As Long
    If Not mMapOn Then
        SKW_TeAt = base + i
    ElseIf i < mMapN Then
        SKW_TeAt = mMap(i)
    ElseIf mMapN > 0 Then
        SKW_TeAt = mMap(mMapN - 1) + 1 + i - mMapN
    Else
        SKW_TeAt = base + i
    End If
End Function

' The place of n letters from at (from 0) of the paragraph read last, set on r. False when they are not side by side in
' the document (a field or a tracked deletion runs between them), are hidden, or are not the words read.
Public Function SKW_TeSpan(ByVal r As Object, ByVal base As Long, ByVal t As String, ByVal at As Long, ByVal n As Long) As Boolean
    Dim a As Long, b As Long, hid As Long
    If n < 1 Then Exit Function
    a = SKW_TeAt(base, at)
    b = SKW_TeAt(base, at + n - 1) + 1
    If b - a <> n Then mMissed = mMissed + 1: Exit Function
    On Error GoTo Miss
    r.SetRange a, b
    If r.Text <> Mid$(t, at + 1, n) Then mMissed = mMissed + 1: Exit Function
    hid = r.Font.Hidden
    SKW_TeSpan = (hid = 0)                               ' hidden words are never touched, and are not a place missed
    Exit Function
Miss:
    mMissed = mMissed + 1
End Function

Public Function SKW_TeOneLine(ByVal s As String) As String
    s = Replace(Replace(Replace(Replace(Replace(s, vbCr, " "), vbLf, " "), Chr$(11), " "), Chr$(7), " "), vbTab, " ")
    SKW_TeOneLine = Trim$(s)
End Function

Public Function SKW_TeAround(ByVal t As String, ByVal at As Long, ByVal n As Long) As String
    Dim a As Long
    a = at - 25
    If a < 0 Then a = 0
    SKW_TeAround = SKW_TeOneLine(Mid$(t, a + 1, at - a) & "[" & Mid$(t, at + 1, n) & "]" & Mid$(t, at + n + 1, 25))
End Function

' The three parts of the document a technical edit reads.
Public Function SKW_TeStories(ByVal d As Object) As Collection
    Dim c As New Collection, st As Object
    For Each st In SKW_Stories(d)
        If st.StoryType = wdMainTextStory Or st.StoryType = wdFootnotesStory Or st.StoryType = wdEndnotesStory Then c.Add st
    Next
    Set SKW_TeStories = c
End Function

' ---------------------------------------------------------------------
' Quotation marks (techquotes.py, the same steps in the same order)
' ---------------------------------------------------------------------
Private Function IsNum(ByVal c As String) As Boolean
    IsNum = c Like "[0-9]"
End Function

Private Function IsLetter(ByVal c As String) As Boolean
    If Len(c) = 0 Then Exit Function
    IsLetter = (c Like "[A-Za-z]") Or (AscW(c) >= 192 And AscW(c) < 592 And AscW(c) <> 215 And AscW(c) <> 247)
End Function

Private Function IsWordChar(ByVal c As String) As Boolean
    IsWordChar = IsNum(c) Or IsLetter(c)
End Function

' A space, a tab, a line break or a mark that is no letter (a note's number, a picture).
Private Function IsGap(ByVal c As String) As Boolean
    If Len(c) = 0 Then Exit Function
    IsGap = (AscW(c) >= 0 And AscW(c) <= 32) Or AscW(c) = 160
End Function

Private Function At1(ByVal t As String, ByVal i As Long) As String
    If i >= 0 Then At1 = Mid$(t, i + 1, 1)               ' i from 0
End Function

Private Function MarkOpens(ByVal t As String, ByVal i As Long) As Boolean
    Dim before As String, after As String, ok As Boolean
    before = At1(t, i - 1): after = At1(t, i + 1)
    If Len(after) = 0 Then Exit Function
    If IsGap(after) Then Exit Function
    If Len(before) = 0 Then
        ok = True
    ElseIf IsGap(before) Or InStr("([{/-" & ChrW(8211) & ChrW(8212), before) > 0 Then
        ok = True
    ElseIf InStr("""'" & ChrW(8220) & ChrW(8216), before) > 0 Then
        ok = MarkOpens(t, i - 1)
    End If
    MarkOpens = ok
End Function

Private Function ClosesLater(ByVal t As String, ByVal i As Long, ByVal mk As String, ByVal curl As String) As Boolean
    Dim j As Long, c As String
    For j = i + 1 To Len(t) - 1
        c = At1(t, j)
        If c = curl Then ClosesLater = True: Exit Function
        If mk = """" And AscW(c) = 8220 Then Exit Function
        If c = mk Then
            If MarkOpens(t, j) Then Exit Function
            If mk = """" Then
                If Not IsNum(At1(t, j - 1)) Then ClosesLater = True: Exit Function
            Else
                If Not IsWordChar(At1(t, j + 1)) Then ClosesLater = True: Exit Function
            End If
        End If
    Next
End Function

' The word right after an apostrophe that starts one ('90s, 'em), or "".
Private Function Elided(ByVal t As String, ByVal i As Long) As String
    Dim ms As Object
    Set ms = SKW_TeRx("^(\d\ds?|tis|twas|em|til|cause|round|bout|n)(?!\w)", True).Execute(Mid$(t, i + 2, 8))
    If ms.Count > 0 Then Elided = ms(0).SubMatches(0)
End Function

' The start (from 0) of the number a mark at i measures, or -1: 12" pipe, 6'2", 5 1/2". A year is none, nor is an angle.
Public Function SKW_TeAmountAt(ByVal t As String, ByVal i As Long) As Long
    Dim a As Long, ms As Object, n As String, b As String
    SKW_TeAmountAt = -1
    If i < 1 Then Exit Function
    If Not IsNum(At1(t, i - 1)) Then Exit Function
    If i > 24 Then a = i - 24
    Set ms = SKW_TeRx("(^|[^\w.,/" & ChrW(176) & "]|[\d""'" & ChrW(8221) & ChrW(8217) & " ]x)(\d(?:[\d,]*\d)?(?:\.\d+)?(?:[ \-]\d+/\d+)?|\d+/\d+)$").Execute(Mid$(t, a + 1, i - a))
    If ms.Count = 0 Then Exit Function
    n = ms(0).SubMatches(1)
    If SKW_TeRx("^(?:1[5-9]|20)\d\d$").Test(n) Then Exit Function
    a = i - Len(n)
    b = At1(t, a - 1)
    If b = " " Then b = At1(t, a - 2)
    If b = ChrW(176) Then Exit Function
    If a > 1 And IsFoot(At1(t, a - 1)) Then
        If IsNum(At1(t, a - 2)) Then
            If SKW_TeAmountAt(t, a - 1) < 0 Then Exit Function
        End If
    End If
    SKW_TeAmountAt = a
End Function

Private Function IsFoot(ByVal c As String) As Boolean
    If Len(c) > 0 Then IsFoot = InStr("'" & ChrW(8217) & ChrW(8242), c) > 0
End Function

Private Function IsInch(ByVal c As String) As Boolean
    If Len(c) > 0 Then IsInch = InStr("""" & ChrW(8221) & ChrW(8243), c) > 0
End Function

' The measurements in feet or inches written another way than Rules says: "at|length|right words" each, joined by line feeds.
' way: Straight marks or Words. The app decides the same way (techquotes.measures: change both).
Public Function SKW_TeSizes(ByVal t As String, ByVal way As String) As String
    Dim v As Variant, k As Long, i As Long, a As Long, b As Long, feet As Boolean, n As String, n2 As String, fixTo As String, out As String, raw As String
    v = Split(SKW_TeSizeMarks(t), "|")
    k = 0
    Do While k <= UBound(v)
        i = CLng(v(k)): k = k + 1
        a = SKW_TeAmountAt(t, i)
        If a >= 0 Then
            b = i + 1
            feet = IsFoot(At1(t, i))
            n = Mid$(t, a + 1, i - a): n2 = ""
            If feet And k <= UBound(v) Then
                If IsInch(At1(t, CLng(v(k)))) Then
                    n2 = Mid$(t, b + 1, CLng(v(k)) - b)
                    If SKW_TeRx("^(?:[ \-]?\d(?:[\d,]*\d)?(?:\.\d+)?(?:[ \-]\d+/\d+)?|[ \-]?\d+/\d+)$").Test(n2) Then
                        b = CLng(v(k)) + 1: k = k + 1
                    Else
                        n2 = ""
                    End If
                End If
            End If
            raw = Mid$(t, a + 1, b - a)
            If way = "Words" Then
                fixTo = n & IIf(feet, " ft", " in")
                If Len(n2) > 0 Then fixTo = fixTo & " " & SKW_TeRx("^[ \-]").Replace(n2, "") & " in"
                If IsWordChar(At1(t, b)) Then fixTo = fixTo & " "
            Else
                fixTo = n & IIf(feet, "'", """")
                If Len(n2) > 0 Then fixTo = fixTo & n2 & """"
            End If
            If fixTo <> raw Then out = out & vbLf & a & "|" & Len(raw) & "|" & fixTo
        End If
    Loop
    SKW_TeSizes = Mid$(out, 2)
End Function

Public Function SKW_TeSizeMarks(ByVal t As String) As String
    Dim s As String
    WalkMarks t, s
    SKW_TeSizeMarks = Mid$(s, 2)
End Function

' The wrong marks in t: "at|right mark" each, joined by line feeds. way: Smart or Straight.
Public Function SKW_TeQuoteMarks(ByVal t As String, ByVal way As String) As String
    Dim i As Long, c As String, s As String, ld As String, rd As String, ls As String, rs As String, sizes As String
    ld = ChrW(8220): rd = ChrW(8221): ls = ChrW(8216): rs = ChrW(8217)
    If way = "Straight" Then
        For i = 0 To Len(t) - 1
            c = At1(t, i)
            If c = ld Or c = rd Then s = s & vbLf & i & "|"""
            If c = ls Or c = rs Then s = s & vbLf & i & "|'"
        Next
        SKW_TeQuoteMarks = Mid$(s, 2)
        Exit Function
    End If
    If InStr(t, """") = 0 And InStr(t, "'") = 0 And InStr(t, ls) = 0 Then Exit Function
    SKW_TeQuoteMarks = WalkMarks(t, sizes)
End Function

' Smart's marks, as SKW_TeQuoteMarks gives them. sizes gets "|at" for each mark that stands for feet or inches.
Private Function WalkMarks(ByVal t As String, ByRef sizes As String) As String
    Dim i As Long, c As String, prev As String, nxt As String, s As String, w As String, take As Boolean, closes As Boolean, size1 As Boolean
    Dim openD As Boolean, openS As Boolean, ld As String, rd As String, ls As String, rs As String
    ld = ChrW(8220): rd = ChrW(8221): ls = ChrW(8216): rs = ChrW(8217)
    If InStr(t, """") = 0 And InStr(t, "'") = 0 And InStr(t, ls) = 0 And InStr(t, rs) = 0 And InStr(t, rd) = 0 And _
       InStr(t, ChrW(8242)) = 0 And InStr(t, ChrW(8243)) = 0 Then Exit Function
    For i = 0 To Len(t) - 1
        c = At1(t, i)
        prev = At1(t, i - 1): nxt = At1(t, i + 1)
        If c = ld Then
            openD = True
        ElseIf c = rd Then
            size1 = False
            If SKW_TeAmountAt(t, i) >= 0 Then
                size1 = Not openD
                If openD Then size1 = ClosesLater(t, i, """", rd)
            End If
            If size1 Then sizes = sizes & "|" & i Else openD = False
        ElseIf c = rs Then
            size1 = False
            If Not openS And Not IsLetter(nxt) Then size1 = SKW_TeAmountAt(t, i) >= 0
            If size1 Then
                sizes = sizes & "|" & i
            ElseIf Not IsWordChar(nxt) Then
                openS = False
            End If
        ElseIf c = ChrW(8242) Or c = ChrW(8243) Then       ' a prime
            If SKW_TeAmountAt(t, i) >= 0 Then sizes = sizes & "|" & i
        ElseIf c = ls Then
            If SKW_TeRx("^\d\ds?(?!\w)").Test(Mid$(t, i + 2, 8)) Then
                s = s & vbLf & i & "|" & rs                ' Word curls the '90s the wrong way
            Else
                openS = True
            End If
        ElseIf c = """" Then
            If MarkOpens(t, i) Then
                s = s & vbLf & i & "|" & ld: openD = True
            Else
                take = True
                If IsNum(prev) Then
                    If Not openD Then
                        take = False                       ' inches
                    ElseIf ClosesLater(t, i, """", rd) Then
                        take = False
                    End If
                ElseIf prev = "'" And IsNum(At1(t, i - 2)) And Not openD Then
                    take = False
                End If
                If take Then
                    s = s & vbLf & i & "|" & rd: openD = False
                ElseIf SKW_TeAmountAt(t, i) >= 0 Then
                    sizes = sizes & "|" & i
                End If
            End If
        ElseIf c = "'" Then
            If IsNum(prev) And Not IsLetter(nxt) And Not openS Then
                If SKW_TeAmountAt(t, i) >= 0 Then sizes = sizes & "|" & i   ' feet; else minutes
            ElseIf MarkOpens(t, i) Then
                closes = ClosesLater(t, i, "'", rs)
                w = Elided(t, i)
                If Not closes Then
                    s = s & vbLf & i & "|" & rs
                ElseIf Len(w) > 0 And IsNum(Left$(w, 1)) Then
                    s = s & vbLf & i & "|" & rs
                Else
                    s = s & vbLf & i & "|" & ls: openS = True
                End If
            Else
                s = s & vbLf & i & "|" & rs
                openS = openS And IsWordChar(nxt)
            End If
        End If
    Next
    WalkMarks = Mid$(s, 2)
End Function

' ---------------------------------------------------------------------
' The scan
' ---------------------------------------------------------------------
Public Function SKW_TeItem(ByVal rule As String, ByVal st As Long, ByVal at As Long, ByVal raw As String, ByVal fixTo As String, _
                           ByVal words As String, ByVal tracked As Boolean, ByVal note As String) As Object
    Dim x As Object
    Set x = CreateObject("Scripting.Dictionary")
    x("rule") = rule: x("st") = st: x("at") = at: x("raw") = raw: x("fix") = fixTo: x("words") = words
    x("tracked") = tracked: x("note") = note
    Set SKW_TeItem = x
End Function

Private Sub Add(ByVal out As Collection, ByVal claimed As Object, ByVal rule As String, ByVal st As Object, ByVal base As Long, _
                ByVal t As String, ByVal at As Long, ByVal n As Long, ByVal fixTo As String, ByVal note As String)
    Dim i As Long, r As Object, raw As String
    raw = Mid$(t, at + 1, n)
    If raw = fixTo Then Exit Sub
    For i = at To at + n - 1
        If claimed.Exists(i) Then Exit Sub                 ' another rule has this place already
    Next
    Set r = st.Duplicate
    If Not SKW_TeSpan(r, base, t, at, n) Then Exit Sub
    For i = at To at + n - 1
        claimed(i) = 1
    Next
    out.Add SKW_TeItem(rule, st.StoryType, r.Start, raw, fixTo, SKW_TeAround(t, at, n) & "  ->  " & _
        IIf(Len(Trim$(fixTo)) = 0, "one space", SKW_TeOneLine(fixTo)), Len(note) > 0, note)
End Sub

' The sentence of t that holds letter at (from 0).
Private Function SentenceAt(ByVal t As String, ByVal at As Long, ByVal stops As Object) As String
    Dim m As Object, a As Long, b As Long
    b = Len(t)
    For Each m In stops
        If m.FirstIndex + 1 <= at Then
            a = m.FirstIndex + m.Length
        Else
            b = m.FirstIndex + 1
            Exit For
        End If
    Next
    SentenceAt = Mid$(t, a + 1, b - a)
End Function

' A count of 10 or more in numerals in the sentence: then every number of that kind stays a numeral (Chicago 9.7).
Private Function BigIn(ByVal s As String) As Boolean
    Dim m As Object, x As String, before As String, at As Long
    For Each m In SKW_TeRx("(^|[^\w.,/\-])(" & T_NUM & ")(?![\w/\-])").Execute(s)
        x = Replace(m.SubMatches(1), ",", "")
        at = m.FirstIndex + Len(m.SubMatches(0))
        before = Left$(s, at)
        If Not SKW_TeRx("^(?:1[5-9]|20)\d\d$").Test(x) And Not SKW_TeIdent(before) Then
            If Not SKW_TeRx(T_LABEL, True).Test(Right$(before, 12)) Then
                If Val(x) >= 10 Then BigIn = True: Exit Function
            End If
        End If
    Next
End Function

Private Function TensValue(ByVal w As String) As String
    Dim a As Variant, v As Variant, i As Long
    a = Split(T_TENS, "|")
    v = Array("10", "11", "12", "13", "14", "15", "16", "17", "18", "19", "20", "30", "40", "50", "60", "70", "80", "90")
    For i = 0 To UBound(a)
        If a(i) = LCase$(w) Then TensValue = v(i): Exit Function
    Next
End Function

Private Function SmallValue(ByVal w As String) As Long
    Dim a As Variant, i As Long
    a = Split(T_SMALL, "|")
    For i = 0 To UBound(a)
        If a(i) = LCase$(w) Then SmallValue = i + 1
    Next
End Function

Private Sub Numbers(ByVal out As Collection, ByVal claimed As Object, ByVal st As Object, ByVal base As Long, ByVal t As String, _
                    ByVal small As Boolean, ByVal large As Boolean)
    Dim m As Object, at As Long, before As String, stops As Object, w As String, ap As String
    ap = "'""" & ChrW(8217) & ChrW(8221) & ChrW(176) & ChrW(8211) & ChrW(8212)
    If small Then
        Set stops = SKW_TeRx("[.!?][""'" & ChrW(8221) & ChrW(8217) & ")]?\s+(?=[A-Z0-9""" & ChrW(8220) & "(])").Execute(t)
        For Each m In SKW_TeRx("(^|[^\w.,$/\-" & ChrW(8211) & ChrW(8212) & "])([1-9])(?![\w.,%/:\-" & ap & "])(?!\s*(?:" & T_UNITS & "|" & _
                              ChrW(181) & "m|" & ChrW(181) & "s|percent)\b)(?!\s*[%" & ChrW(176) & "])").Execute(t)
            at = m.FirstIndex + Len(m.SubMatches(0))
            before = Right$(Left$(t, at), 12)
            If at > 0 And Not SKW_TeRx(T_LABEL, True).Test(before) And Not SKW_TeRx("^\s*\d").Test(Mid$(t, at + 2, 3)) And _
               Not SKW_TeRx("(\d|[.!?])\s+$").Test(before) Then
                If Not BigIn(SentenceAt(t, at, stops)) Then
                    Add out, claimed, "numbers_small", st, base, t, at, 1, Split(T_SMALL, "|")(CLng(m.SubMatches(1)) - 1), _
                        "Numbers: one to nine spelled out in running text (Chicago 9.3, as Rules keeps it)."
                End If
            End If
        Next
    End If
    If Not large Then Exit Sub
    For Each m In SKW_TeRx("\b(?:(" & T_SMALL & ") hundred\b(?! (?:and )?(?:" & T_SMALL & "|" & T_TENS & "|" & T_BIG & ")\b)|(" & _
                          T_TENS & ")\b(?![\- ](?:" & T_SMALL & ")\b)(?! (?:" & T_BIG & ")\b))", True).Execute(t)
        at = m.FirstIndex
        before = Left$(t, at)
        If at > 0 And Not SKW_TeRx("[.!?]\s+$").Test(before) And _
           Not SKW_TeRx("(?:\b(?:" & T_BIG & ")(?: and)?|\b(?:" & T_SMALL & "|" & T_TENS & "))[ \-]$", True).Test(before) Then
            If Len(m.SubMatches(0)) > 0 Then w = SmallValue(m.SubMatches(0)) & "00" Else w = TensValue(m.SubMatches(1))
            Add out, claimed, "numbers_large", st, base, t, at, m.Length, w, _
                "Numbers: 10 and up as numerals (Chicago 9.3, as Rules keeps it)."
        End If
    Next
End Sub

' The places in the document, for the rules in use. rules: the ones to read, "" for all of them.
Public Function SKW_TtScan(ByVal d As Object, Optional ByVal rules As String = "") As Collection
    Dim out As New Collection, st As Object, p As Object, t As String, base As Long, claimed As Object, m As Object, a As Variant, x As Variant, sizeWay As String
    Dim on1 As Object, way As String, sp As String, head As Boolean, tbl As Boolean, moved As Object, at As Long, bare As Boolean
    Set on1 = CreateObject("Scripting.Dictionary")
    For Each a In Split(IIf(Len(rules) > 0, rules, SKW_TT_RULES), "|")
        on1(CStr(a)) = SKW_TeRuleOn(CStr(a))
    Next
    way = SKW_TeRuleValue("quotes", "Smart")
    sizeWay = SKW_TeRuleValue("feet_inches", "Straight marks")
    on1("quote_punct") = SKW_TeRuleOn("quote_punct")
    sp = "[ " & ChrW(160) & "]"
    SKW_TeStart d
    For Each st In SKW_TeStories(d)
        For Each p In st.Paragraphs
            t = SKW_TeParaText(p)
            If Len(t) > 1 Then
                If Not SKW_TeIsToc(p) Then
                    base = p.Range.Start
                    Set claimed = CreateObject("Scripting.Dictionary")
                    If on1("doubled") Then
                        For Each m In SKW_TeRx("\b(\w+)(" & sp & "+)\1\b", True).Execute(t)
                            If InStr("|had|that|is|", "|" & LCase$(m.SubMatches(0)) & "|") = 0 And Not SKW_TeRx("^\d+$").Test(m.SubMatches(0)) Then
                                Add out, claimed, "doubled", st, base, t, m.FirstIndex, m.Length, m.SubMatches(0), ""
                            End If
                        Next
                    End If
                    If on1("space_punct") And InStr(t, " ") > 0 Then
                        For Each m In SKW_TeRx("(\w)(" & sp & "+)([,.;:])(?=\s|$)(?!\s\.)").Execute(t)
                            Add out, claimed, "space_punct", st, base, t, m.FirstIndex + 1, m.Length - 1, m.SubMatches(2), ""
                        Next
                    End If
                    If on1("spaces") And InStr(t, "  ") > 0 Then
                        For Each m In SKW_TeRx("(\S)( {2,})(?=\S)").Execute(t)
                            Add out, claimed, "spaces", st, base, t, m.FirstIndex + 1, Len(m.SubMatches(1)), " ", ""
                        Next
                    End If
                    If on1("unit_space") Then
                        For Each m In SKW_TeRx("\b(?!(?:\d0|[12]\d\d0)s\b)(\d+(?:\.\d+)?)(" & T_UNITS & "|" & ChrW(181) & "m|" & ChrW(181) & "s|" & ChrW(176) & "C|" & ChrW(176) & "F)\b").Execute(t)
                            Add out, claimed, "unit_space", st, base, t, m.FirstIndex, m.Length, m.SubMatches(0) & " " & m.SubMatches(1), ""
                        Next
                    End If
                    head = SKW_TeIsHead(p)
                    If on1("feet_inches") Then
                        For Each a In Split(SKW_TeSizes(t, sizeWay), vbLf)
                            Add out, claimed, "feet_inches", st, base, t, CLng(Split(a, "|")(0)), CLng(Split(a, "|")(1)), CStr(Split(a, "|")(2)), _
                                IIf(sizeWay = "Words", "Feet and inches: written ft and in, as Rules says.", "")
                        Next
                    End If
                    If on1("quotes") Then
                        x = SKW_TeQuoteMarks(t, way)
                        If Len(x) > 0 Then
                            Set moved = CreateObject("Scripting.Dictionary")
                            If on1("quote_punct") And Not head Then
                                ' Fix Dashes and Numbers makes these right as it moves the period or comma inside (not in a table)
                                For Each m In SKW_TeRx("([A-Za-z.!?%)])([" & ChrW(8221) & """])([.,])").Execute(t)
                                    moved(m.FirstIndex + 1) = 1
                                Next
                                If moved.Count > 0 Then
                                    If p.Range.Information(wdWithInTable) Then moved.RemoveAll
                                End If
                            End If
                            For Each a In Split(x, vbLf)
                                at = CLng(Split(a, "|")(0))
                                If Not moved.Exists(at) Then Add out, claimed, "quotes", st, base, t, at, 1, CStr(Split(a, "|")(1)), ""
                            Next
                        End If
                    End If
                    If on1("serial_comma") And InStr(t, ", ") > 0 Then
                        For Each m In SKW_TeRx("\b(\w+), (\w+(?: \w+)?) (and|or) (\w+)").Execute(t)
                            Add out, claimed, "serial_comma", st, base, t, m.FirstIndex + Len(m.SubMatches(0)) + 2, Len(m.SubMatches(1)), _
                                m.SubMatches(1) & ",", "Lists: a comma before and or or in a list of three or more (Chicago 6.19)."
                        Next
                    End If
                    If on1("numbers_small") Or on1("numbers_large") Then
                        bare = SKW_TeRx("(^|\D)[1-9](?!\d)").Test(t)
                        If bare Or SKW_TeRx("\b(?:" & T_TENS & "|hundred)\b", True).Test(t) Then
                            tbl = p.Range.Information(wdWithInTable)
                            If Not tbl Then Numbers out, claimed, st, base, t, on1("numbers_small") And Not head And bare, on1("numbers_large")
                        End If
                    End If
                End If
            End If
        Next
    Next
    Set SKW_TtScan = out
End Function

Public Function SKW_TeIsToc(ByVal p As Object) As Boolean
    Dim nm As String
    On Error Resume Next
    nm = LCase$(p.Style.NameLocal)
    SKW_TeIsToc = (nm Like "toc*") Or (nm = "table of figures")
End Function

Public Function SKW_TeIsHead(ByVal p As Object) As Boolean
    On Error Resume Next
    SKW_TeIsHead = (p.OutlineLevel <> wdOutlineLevelBodyText)
End Function

' ---------------------------------------------------------------------
' One change
' ---------------------------------------------------------------------
' r holds raw and becomes fixTo: tracked with a comment (note) or plain. Only the letters that differ are touched, so
' formatting on the others stays; a tracked change of a word takes the whole word. sup: from this letter on, superscript.
' False when r does not hold raw any more.
Public Function SKW_TeEdit(ByVal d As Object, ByVal r As Object, ByVal raw As String, ByVal fixTo As String, ByVal tracked As Boolean, _
                           ByVal note As String, Optional ByVal sup As Long = -1) As Boolean
    Dim a As Long, b As Long, most As Long, m As Object, mid1 As String, st As Long, grown As Long
    If r.Text <> raw Then Exit Function
    most = IIf(Len(raw) < Len(fixTo), Len(raw), Len(fixTo))
    Do While a < most
        If Mid$(raw, a + 1, 1) <> Mid$(fixTo, a + 1, 1) Then Exit Do
        a = a + 1
    Loop
    Do While b < most - a
        If Mid$(raw, Len(raw) - b, 1) <> Mid$(fixTo, Len(fixTo) - b, 1) Then Exit Do
        b = b + 1
    Loop
    If tracked And Len(raw) > a + b And Len(fixTo) > a + b Then a = 0: b = 0
    mid1 = Mid$(fixTo, a + 1, Len(fixTo) - a - b)
    st = r.Start
    d.TrackRevisions = tracked
    Set m = r.Duplicate
    m.SetRange st + a, st + Len(raw) - b
    If m.Start = m.End Then m.InsertAfter mid1 Else m.Text = mid1
    If sup >= 0 Then
        m.SetRange st + sup, st + Len(fixTo)
        m.Font.Superscript = True
    End If
    SKW_TeEdit = True
    If Len(note) = 0 Then Exit Function
    grown = IIf(tracked, Len(raw) + Len(mid1), Len(fixTo))  ' tracked, the words taken out are still there, struck through
    On Error Resume Next                                    ' a note's story can refuse a comment; the change stands
    m.SetRange st, st + grown
    d.Comments.Add m, note & " Was: " & raw
End Function
