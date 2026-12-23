Attribute VB_Name = "SKW_PageFit"
' =====================================================================
' Stationkeeper Tools: Fit to Page Limit (1.56.0, with Stationkeeper 4.301.0; PL-2 and PL-3 of "Fit to the page limit" on
' claude/stationkeeper-where-things-stand-direction.md). His cards of 2026-12-22: "Report, plus a macro for each fix",
' "In Word, with the count in the app", "Sizes and spacing" first, "The whole volume"; "The volume lead" decides word cuts.
'   FitToPageLimit  opens a window beside the document. It counts the volume against its limit (the pages the limit leaves
'                   out are named), lists the sizes and spacings that are looser than they must be, with what the RFP
'                   allows and about how much each saves, and lists where else space is going, with Show. Nothing is
'                   ticked at the start and nothing changes until Tighten Ticked. Each ticked fix changes the styles for
'                   the whole volume as its own Undo step, Word counts again, and Undo Last Fix takes the last one back.
' Never offered: a value tighter than the RFP allows (the app sends the looser of the RFP's smallest and the page-limited
' value on Rules), condensed letters, Exactly line spacing. Words are never cut or changed. No list or rule is written.
' The page count is a working count: the final PDF's count settles it (decision 127).
' The window (frmSKWPageFit) calls the functions here; the tests call them too.
' =====================================================================
Option Explicit

Private Const COUNT_FILE As String = "page_count_word.json"
Private Const MIXED As Long = 9999999
Private Const NEAR As Single = 0.03          ' rounding in a Word file is not a difference

Private mDoc As Object
Private mFixes As Collection        ' each a Dictionary: key, item, label, change, says, save, to, kind (style/hand/margin), targets, ticked
Private mByHand As Collection       ' each a Dictionary: key, what, page, words, a, b
Private mNot As String              ' what is not offered, and why
Private mDone As Collection         ' the fixes made in this window, last one last: label, snap (what|name|property|value)
Private mSty As Object              ' style name -> Dictionary: roles (role -> characters), paras
Private mHeads As Collection        ' headings: Dictionary rng, level, text, acr/app/res
Private mVolume As String, mLimit As Long, mLeaves As String, mFold As Long, mFrom As String, mHow As String
Private mBy As String               ' how the limit was found: name, only limit, picked
Private mRow As Long                ' the limit row in use (1-based), 0 none

' The last count
Private mPages As Long, mStart() As Long, mOut() As String, mCounted As Double, mTail As Single, mLastIn As Long

' The paragraphs read
Private nP As Long, pA() As Long, pB() As Long, pSty() As String, pRole() As String, pSize() As Single, pBef() As Single
Private pAft() As Single, pLin() As Single, pTight() As String, pPic() As Boolean, pMark() As String

' ---------------------------------------------------------------------
' Numbers and words
' ---------------------------------------------------------------------
Private Function Num(ByVal v As Double, Optional ByVal places As Long = 2) As String
    Dim s As String
    s = Trim$(Str$(Round(v, places)))            ' Str$ always writes a period, whatever the PC's settings
    If Left$(s, 1) = "." Then s = "0" & s
    If Left$(s, 2) = "-." Then s = "-0" & Mid$(s, 2)
    Num = s
End Function

Private Function F(ByVal r As Object, ByVal k As String) As String
    If r.Exists(k) Then F = Trim$(CStr(r(k)))
End Function

Private Function Amount(ByVal v As Double, ByVal unit As String) As String
    Select Case unit
        Case "lines"
            If Abs(v - 1) < NEAR Then
                Amount = "single"
            ElseIf Abs(v - 2) < NEAR Then
                Amount = "double"
            Else
                Amount = Num(v) & " lines"
            End If
        Case Else: Amount = Num(v) & " " & unit
    End Select
End Function

Private Function Flat(ByVal s As String) As String
    s = Replace(Replace(Replace(Replace(Replace(s, vbCr, " "), Chr$(12), " "), Chr$(7), " "), Chr$(11), " "), vbTab, " ")
    s = Replace(s, ChrW(160), " ")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    Flat = Trim$(s)
End Function

Private Function Re(ByVal pat As String) As Object
    Set Re = CreateObject("VBScript.RegExp")
    Re.IgnoreCase = True
    Re.Global = True
    Re.Pattern = pat
End Function

' "Volume II", "Vol_2" -> 2; 0 when no volume number is there.
Public Function SKW_PfVolume(ByVal s As String) As Long
    Dim m As Object, t As String
    Set m = Re("vol(?:ume)?[\s_.\-]*(viii|vii|vi|iv|v|iii|ii|i|[1-8])(?![a-z0-9])").Execute(s)
    If m.Count = 0 Then Exit Function
    t = LCase$(m(0).SubMatches(0))
    Select Case t
        Case "i": SKW_PfVolume = 1
        Case "ii": SKW_PfVolume = 2
        Case "iii": SKW_PfVolume = 3
        Case "iv": SKW_PfVolume = 4
        Case "v": SKW_PfVolume = 5
        Case "vi": SKW_PfVolume = 6
        Case "vii": SKW_PfVolume = 7
        Case "viii": SKW_PfVolume = 8
        Case Else: SKW_PfVolume = CLng(t)
    End Select
End Function

' Does a limit's volume ("Volume I", "Technical volume") belong to this file name? As the app matches them.
Public Function SKW_PfMatches(ByVal limitFor As String, ByVal fileName As String) As Boolean
    Dim w As String
    If Len(limitFor) = 0 Or LCase$(limitFor) = "proposal" Then Exit Function
    If SKW_PfVolume(limitFor) > 0 Then
        SKW_PfMatches = (SKW_PfVolume(limitFor) = SKW_PfVolume(fileName))
    Else
        w = Trim$(Replace(LCase$(limitFor), " volume", ""))
        SKW_PfMatches = Len(w) > 0 And InStr(1, fileName, w, vbTextCompare) > 0
    End If
End Function

' ---------------------------------------------------------------------
' The limit
' ---------------------------------------------------------------------
Private Function LimitRows() As Collection
    Dim c As New Collection, r As Object
    For Each r In SKW_Rows("Page limits")
        If IsNumeric(F(r, "max pages")) And Len(F(r, "max pages")) > 0 Then c.Add r
    Next
    Set LimitRows = c
End Function

' The limits to pick from, one line each: "Volume I (50 pages)".
Public Function SKW_PfLimits() As String
    Dim r As Object, s As String
    For Each r In LimitRows()
        s = s & IIf(Len(s) > 0, vbLf, "") & IIf(Len(F(r, "heading")) > 0, F(r, "heading"), "Whole document") & " (" & F(r, "max pages") & " pages)"
    Next
    SKW_PfLimits = s
End Function

Public Function SKW_PfLimitRow() As Long
    SKW_PfLimitRow = mRow
End Function

' Uses the limit in that row of SKW_PfLimits; 0 finds the one for this document by its file name.
Public Sub SKW_PfUseLimit(ByVal n As Long)
    Dim c As Collection, i As Long, nm As String
    Set c = LimitRows()
    mRow = 0: mVolume = "": mLimit = 0: mLeaves = "": mFold = 1: mFrom = "": mHow = "": mBy = "name"
    If n >= 1 And n <= c.Count Then
        mRow = n: mBy = "picked"
    Else
        If mDoc Is Nothing Then nm = ActiveDocument.Name Else nm = mDoc.Name
        For i = 1 To c.Count
            If SKW_PfMatches(F(c(i), "heading"), SKW_Stem(nm)) Then mRow = i: Exit For
        Next
        If mRow = 0 And c.Count = 1 Then
            mRow = 1: mBy = "only limit"
            mHow = "The file's name does not say which volume it is; the only limit found is used."
        ElseIf mRow = 0 And c.Count > 1 Then
            mHow = "The file's name does not say which volume it is. Pick its limit above."
        End If
    End If
    If mRow > 0 Then
        mVolume = F(c(mRow), "heading")
        mLimit = CLng(F(c(mRow), "max pages"))
        mLeaves = LCase$(F(c(mRow), "leaves out"))
        mFrom = F(c(mRow), "counted from")
        If IsNumeric(F(c(mRow), "foldout")) And Len(F(c(mRow), "foldout")) > 0 Then mFold = CLng(F(c(mRow), "foldout"))
        If mFold < 1 Then mFold = 1
    ElseIf c.Count = 0 And Len(SKW_Setting("PageLimitTotal", "")) > 0 Then
        If IsNumeric(SKW_Setting("PageLimitTotal", "")) Then mLimit = CLng(SKW_Setting("PageLimitTotal", "")): mVolume = "Whole document"
    End If
End Sub

Private Function LeftOut(ByVal kind As String) As Boolean
    LeftOut = InStr("," & Replace(mLeaves, " ", "") & ",", "," & kind & ",") > 0
End Function

Private Function KindName(ByVal kind As String) As String
    Select Case kind
        Case "cover": KindName = "cover"
        Case "toc": KindName = "contents"
        Case "acronyms": KindName = "acronym list"
        Case "resumes": KindName = "resumes"
        Case "dividers": KindName = "blank pages"
        Case "appendices": KindName = "appendices"
        Case Else: KindName = kind
    End Select
End Function

' ---------------------------------------------------------------------
' Counting. Word lays the pages out; the parts the limit leaves out are found by page, as Submission Check finds them in
' the PDF. The last counted page counts for the part of it that is used.
' ---------------------------------------------------------------------
Private Function PhysPage(ByVal pos As Long) As Long
    PhysPage = mDoc.Range(pos, pos).Information(wdActiveEndPageNumber)
End Function

' Where page i starts. Word's own Go To first; when its answer is on another page, by halving.
Private Function PageStart(ByVal i As Long, ByVal lo As Long, ByVal hi As Long) As Long
    Dim g As Long, m As Long
    If i = 1 Then PageStart = 0: Exit Function
    g = -1
    On Error Resume Next
    g = mDoc.GoTo(What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=i).Start
    On Error GoTo 0
    If g > 0 Then
        If PhysPage(g) = i Then
            If PhysPage(g - 1) < i Then PageStart = g: Exit Function
        End If
    End If
    Do While lo < hi
        m = (lo + hi) \ 2
        If PhysPage(m) < i Then lo = m + 1 Else hi = m
    Loop
    PageStart = lo
End Function

' How far down its page's text area a place's line ends, 0 to 1; 1 when Word gives no position.
Private Function DownPage(ByVal pos As Long) As Single
    Dim r As Object, y As Single, h As Single, ps As Object, sz As Single
    On Error GoTo Whole
    Set r = mDoc.Range(pos, pos)
    y = r.Information(wdVerticalPositionRelativeToPage)
    If y < 0 Then GoTo Whole
    Set ps = r.Sections(1).PageSetup
    sz = r.Font.Size
    If sz <= 0 Or sz > 100 Then sz = 11
    h = ps.PageHeight - ps.TopMargin - ps.BottomMargin
    DownPage = (y + sz * 1.2 - ps.TopMargin) / h
    If DownPage < 0 Then DownPage = 0
    If DownPage > 1 Then DownPage = 1
    Exit Function
Whole:
    DownPage = 1
End Function

Private Sub ReadHeads()
    Dim i As Long, x As Object, t As String
    Set mHeads = New Collection
    For i = 1 To nP
        If Left$(pRole(i), 7) = "heading" Then
            Set x = CreateObject("Scripting.Dictionary")
            Set x("rng") = mDoc.Range(pA(i), pB(i))
            x("level") = CLng(Mid$(pRole(i), 8))
            t = Flat(x("rng").Text)
            On Error Resume Next
            t = Trim$(x("rng").ListFormat.ListString & " " & t)
            On Error GoTo 0
            x("text") = t
            x("mode") = ""
            If Re("\b(acronyms|abbreviations|acronym list)\b").Test(t) Then x("mode") = "acronyms"
            If Re("\b(resumes?|r" & ChrW(233) & "sum" & ChrW(233) & "s?)\b").Test(t) Then x("mode") = "resumes"
            If Re("^appendix\s+[a-z0-9]\b").Test(t) Then x("mode") = "appendices"
            If Re("^(table of )?contents$").Test(t) Then x("mode") = "toc"
            mHeads.Add x
        End If
    Next
End Sub

Private Sub CountPages()
    Dim i As Long, hi As Long, mode As String, modeLevel As Long, kind As String, h As Object, k As Long, r As Object, t As Object
    Dim w As Double, big As Single, ok As Boolean, at As Long, tocs As New Collection, body As Boolean
    mDoc.Repaginate
    mPages = mDoc.ComputeStatistics(wdStatisticPages)
    hi = mDoc.Content.End - 1
    ReDim mStart(1 To mPages + 1): ReDim mOut(1 To mPages)
    mStart(mPages + 1) = mDoc.Content.End
    For i = 1 To mPages
        SKW_Pulse
        mStart(i) = PageStart(i, IIf(i > 1, mStart(IIf(i > 1, i - 1, 1)), 0), hi)
    Next
    On Error Resume Next
    For Each t In mDoc.TablesOfContents: tocs.Add t.Range: Next
    For Each t In mDoc.TablesOfFigures: tocs.Add t.Range: Next
    On Error GoTo 0
    k = 1
    For i = 1 To mPages
        kind = mode
        body = False
        Do While k <= mHeads.Count
            Set h = mHeads(k)
            If h("rng").Start >= mStart(i + 1) Then Exit Do
            at = h("rng").Start
            If mode = "appendices" Then
                ' from the first appendix on, everything is an appendix
            ElseIf Len(h("mode")) > 0 Then
                mode = h("mode"): modeLevel = h("level")
                If at <= mStart(i) Then
                    kind = mode
                ElseIf Len(Flat(mDoc.Range(mStart(i), at).Text)) = 0 Then
                    kind = mode
                ElseIf kind <> mode Then
                    body = True                     ' it starts partway down: the page still holds counted text
                End If
            ElseIf Len(mode) > 0 And h("level") > modeLevel Then
                ' a heading inside it (a person's name under Resumes)
            Else
                mode = ""
                body = True
            End If
            k = k + 1
        Loop
        If body Then kind = ""
        If i = 1 Then
            kind = "cover"
        ElseIf Len(kind) = 0 Then
            Set r = mDoc.Range(mStart(i), mStart(i + 1))
            For Each t In tocs
                If t.Start < mStart(i + 1) And t.End > mStart(i) And Not body Then kind = "toc"
            Next
            If Len(kind) = 0 Then
                If Re("[A-Za-z]{2,}").Execute(r.Text).Count < 15 Then
                    ok = (r.InlineShapes.Count = 0 And r.Tables.Count = 0)
                    On Error Resume Next
                    If r.ShapeRange.Count > 0 Then ok = False
                    On Error GoTo 0
                    If ok Then kind = "dividers"
                End If
            End If
        End If
        If Len(kind) > 0 Then
            If LeftOut(kind) Then mOut(i) = kind
        End If
    Next
    mCounted = 0: mLastIn = 0
    For i = mPages To 1 Step -1
        If Len(mOut(i)) = 0 Then mLastIn = i: Exit For
    Next
    For i = 1 To mPages
        If Len(mOut(i)) = 0 Then
            w = 1
            If mFold > 1 Then
                With mDoc.Range(mStart(i), mStart(i)).Sections(1).PageSetup
                    big = .PageHeight
                    If .PageWidth > big Then big = .PageWidth
                End With
                If big > 1008 Then w = mFold
            End If
            If i = mLastIn Then
                mTail = DownPage(PageEnd(i))
                w = w * mTail
            End If
            mCounted = mCounted + w
        End If
    Next
    w = mCounted
    mCounted = Round(w, 1)
    ' A line or two onto a page past the limit is over it: rounding never hides that.
    If mLimit > 0 And w > mLimit + 0.001 And mCounted <= mLimit Then mCounted = mLimit + 0.1
End Sub

Private Function PageEnd(ByVal i As Long) As Long
    PageEnd = mStart(i + 1) - 1
    If PageEnd < mStart(i) Then PageEnd = mStart(i)
End Function

Private Function PageOfPos(ByVal pos As Long) As Long
    Dim lo As Long, hi As Long, m As Long
    lo = 1: hi = mPages
    Do While lo < hi
        m = (lo + hi + 1) \ 2
        If mStart(m) <= pos Then lo = m Else hi = m - 1
    Loop
    PageOfPos = lo
End Function

Private Function Counts(ByVal pos As Long) As Boolean
    Counts = Len(mOut(PageOfPos(pos))) = 0
End Function

' Counted pages before a place, with the part of its own page above it.
Private Function CountedTo(ByVal pos As Long, ByVal atStart As Boolean) As Double
    Dim p As Long, i As Long, n As Double, ps As Object, y As Single
    p = PageOfPos(pos)
    For i = 1 To p - 1
        If Len(mOut(i)) = 0 Then n = n + 1
    Next
    If Len(mOut(p)) = 0 Then
        If atStart Then
            On Error Resume Next
            y = -1
            y = mDoc.Range(pos, pos).Information(wdVerticalPositionRelativeToPage)
            Set ps = mDoc.Range(pos, pos).Sections(1).PageSetup
            If y > ps.TopMargin Then n = n + (y - ps.TopMargin) / (ps.PageHeight - ps.TopMargin - ps.BottomMargin)
        Else
            n = n + DownPage(pos)
        End If
    End If
    CountedTo = n
End Function

Private Function OverLine(ByVal n As Double) As String
    Dim over As Double
    If mLimit = 0 Then OverLine = Num(n, 1) & " pages": Exit Function
    over = Round(n - mLimit, 1)
    OverLine = Num(n, 1) & " of " & mLimit & " pages (" & IIf(over > 0, Num(over, 1) & " over", IIf(over = 0, "at the limit", Num(-over, 1) & " to spare")) & ")"
End Function

Public Function SKW_PfTop() As String
    If mLimit = 0 Then
        SKW_PfTop = "No page limit in use: " & OverLine(mCounted)
    Else
        SKW_PfTop = mVolume & ": " & OverLine(mCounted)
    End If
End Function

Public Function SKW_PfOver() As Boolean
    SKW_PfOver = mLimit > 0 And mCounted > mLimit
End Function

Public Function SKW_PfPages() As Double
    SKW_PfPages = mCounted
End Function

' What is not counted, and what to know about the count.
Public Function SKW_PfNotCounted() As String
    Dim i As Long, seen As Object, s As String, k As Variant
    Set seen = CreateObject("Scripting.Dictionary")
    For i = 1 To mPages
        If Len(mOut(i)) > 0 Then seen(mOut(i)) = seen(mOut(i)) + 1
    Next
    For Each k In seen.Keys
        s = s & IIf(Len(s) > 0, ", ", "") & KindName(CStr(k)) & " (" & seen(k) & ")"
    Next
    If Len(s) > 0 Then
        s = "Not counted: " & s & ". Set in the app's " & IIf(Len(mFrom) > 0, mFrom, "page limits") & "."
    ElseIf mRow > 0 And Len(mFrom) = 0 Then
        s = "Every page is counted: no pages are marked as left out for this volume in the app."
    Else
        s = "Every page is counted."
    End If
    If mDoc.Revisions.Count > 0 Then s = s & " Tracked changes are in the document, so deleted text may still take room."
    If Len(mHow) > 0 Then s = mHow & " " & s
    SKW_PfNotCounted = s & " A working count: the final PDF's count settles it."
End Function

' ---------------------------------------------------------------------
' Reading the document
' ---------------------------------------------------------------------
' Line spacing in lines; -1 for Exactly, 0 for At least (neither is a number of lines).
Private Function LinesOf(ByVal pf As Object) As Single
    Select Case pf.LineSpacingRule
        Case wdLineSpaceSingle: LinesOf = 1
        Case wdLineSpace1pt5: LinesOf = 1.5
        Case wdLineSpaceDouble: LinesOf = 2
        Case wdLineSpaceMultiple: LinesOf = pf.LineSpacing / 12
        Case wdLineSpaceExactly: LinesOf = -1
        Case Else: LinesOf = 0
    End Select
End Function

Private Function RoleOf(ByVal nm As String, ByVal lvl As Long, ByVal inTable As Boolean, ByVal capStyle As String) As String
    Dim l As String
    l = LCase$(nm)
    If l Like "toc *" Or l = "table of figures" Or l Like "toc heading*" Then
        RoleOf = "skip"
    ElseIf l = LCase$(capStyle) Or InStr(l, "caption") > 0 Then
        RoleOf = "caption"
    ElseIf inTable Then
        RoleOf = "table"
    ElseIf lvl >= 1 And lvl <= 9 Then
        RoleOf = "heading" & lvl
    ElseIf l = "title" Or l = "subtitle" Then
        RoleOf = "skip"
    Else
        RoleOf = "body"
    End If
End Function

Private Function RoleKey(ByVal role As String) As String
    If Left$(role, 7) = "heading" Then RoleKey = "heading" Else RoleKey = role
End Function

Private Sub ReadParagraphs()
    Dim p As Object, r As Object, pf As Object, n As Long, cap As String, x As Object, t As String, v As Single
    n = mDoc.Paragraphs.Count
    ReDim pA(1 To n): ReDim pB(1 To n): ReDim pSty(1 To n): ReDim pRole(1 To n): ReDim pSize(1 To n): ReDim pBef(1 To n)
    ReDim pAft(1 To n): ReDim pLin(1 To n): ReDim pTight(1 To n): ReDim pPic(1 To n): ReDim pMark(1 To n)
    Set mSty = CreateObject("Scripting.Dictionary")
    mSty.CompareMode = vbTextCompare
    cap = SKW_Setting("CaptionStyle", "Caption")
    nP = 0
    SKW_Steps n, "Paragraph"
    For Each p In mDoc.Paragraphs
        SKW_Step
        nP = nP + 1
        If nP > n Then nP = n: Exit For
        Set r = p.Range
        Set pf = p.Format
        t = r.Text
        pA(nP) = r.Start: pB(nP) = r.End
        pSty(nP) = SKW_ParaStyleName(r)
        pRole(nP) = RoleOf(pSty(nP), pf.OutlineLevel, r.Information(wdWithInTable), cap)
        pSize(nP) = r.Font.Size
        pBef(nP) = pf.SpaceBefore: pAft(nP) = pf.SpaceAfter: pLin(nP) = LinesOf(pf)
        pPic(nP) = InStr(t, ChrW(1)) > 0 Or InStr(t, "/") = 1
        If Len(t) > 3 Then
            v = r.Font.Spacing
            If v < -0.01 And v > -1000 Then pTight(nP) = "Condensed letters (" & Num(v) & " pt)"
            v = r.Font.Scaling
            If v < 99 And v > 0 Then pTight(nP) = "Narrowed letters (" & Num(v) & "%)"
        End If
        If Len(Flat(t)) = 0 And Not pPic(nP) And pRole(nP) <> "table" Then pMark(nP) = "empty"
        If InStr(t, Chr$(12)) > 0 And r.Sections(1).Range.End <> r.End Then pMark(nP) = "break"
        If pf.PageBreakBefore <> 0 And Left$(pRole(nP), 7) <> "heading" Then pMark(nP) = "break"
        If Not mSty.Exists(pSty(nP)) Then
            Set x = CreateObject("Scripting.Dictionary")
            Set x("roles") = CreateObject("Scripting.Dictionary")
            mSty.Add pSty(nP), x
        End If
        Set x = mSty(pSty(nP))("roles")
        x(RoleKey(pRole(nP))) = x(RoleKey(pRole(nP))) + Len(t)
    Next
End Sub

' ---------------------------------------------------------------------
' What a style, a hand-formatted paragraph or a section holds
' ---------------------------------------------------------------------
Private Function GetProp(ByVal kind As String, ByVal o As Object, ByVal prop As String) As Double
    Dim pf As Object
    If kind = "margin" Then
        Select Case prop
            Case "top": GetProp = o.PageSetup.TopMargin / 72
            Case "bottom": GetProp = o.PageSetup.BottomMargin / 72
            Case "left": GetProp = o.PageSetup.LeftMargin / 72
            Case "right": GetProp = o.PageSetup.RightMargin / 72
        End Select
        Exit Function
    End If
    If prop = "size" Then GetProp = o.Font.Size: Exit Function
    Set pf = o.ParagraphFormat
    Select Case prop
        Case "lines": GetProp = LinesOf(pf)
        Case "before": GetProp = pf.SpaceBefore
        Case "after": GetProp = pf.SpaceAfter
    End Select
End Function

Private Sub SetProp(ByVal kind As String, ByVal o As Object, ByVal prop As String, ByVal v As Double)
    Dim pf As Object
    If kind = "margin" Then
        Select Case prop
            Case "top": o.PageSetup.TopMargin = v * 72
            Case "bottom": o.PageSetup.BottomMargin = v * 72
            Case "left": o.PageSetup.LeftMargin = v * 72
            Case "right": o.PageSetup.RightMargin = v * 72
        End Select
        Exit Sub
    End If
    If prop = "size" Then o.Font.Size = v: Exit Sub
    Set pf = o.ParagraphFormat
    Select Case prop
        Case "lines"
            If Abs(v - 1) < NEAR Then
                pf.LineSpacingRule = wdLineSpaceSingle
            ElseIf Abs(v - 2) < NEAR Then
                pf.LineSpacingRule = wdLineSpaceDouble
            Else
                pf.LineSpacingRule = wdLineSpaceMultiple
                pf.LineSpacing = v * 12
            End If
        Case "before": pf.SpaceBeforeAuto = False: pf.SpaceBefore = v
        Case "after": pf.SpaceAfterAuto = False: pf.SpaceAfter = v
    End Select
End Sub

' The properties an item is made of.
Private Function PropsOf(ByVal item As String) As Variant
    Select Case item
        Case "body size", "table size", "caption size": PropsOf = Array("size")
        Case "body lines", "table lines": PropsOf = Array("lines")
        Case "body after", "caption after": PropsOf = Array("after", "before")
        Case "heading before": PropsOf = Array("before")
        Case Else: PropsOf = Array(Mid$(item, 8))          ' margin top
    End Select
End Function

Private Function ParaProp(ByVal i As Long, ByVal prop As String) As Single
    Select Case prop
        Case "size": ParaProp = pSize(i)
        Case "lines": ParaProp = pLin(i)
        Case "before": ParaProp = pBef(i)
        Case "after": ParaProp = pAft(i)
    End Select
End Function

' ---------------------------------------------------------------------
' The list of fixes
' ---------------------------------------------------------------------
Private Function FitRow(ByVal item As String) As Object
    Dim r As Object
    For Each r In SKW_Rows("Page fit")
        If LCase$(F(r, "item")) = item Then Set FitRow = r: Exit Function
    Next
End Function

Private Function ToOf(ByVal item As String) As Double
    Dim r As Object
    ToOf = -1
    Set r = FitRow(item)
    If r Is Nothing Then Exit Function
    If Len(F(r, "to")) > 0 Then ToOf = Val(F(r, "to"))
End Function

' The most used size of body text: a larger style (a pull quote, a cover line) is not body text to shrink.
Private Function MainSize(ByVal role As String) As Single
    Dim sizes As Object, i As Long, k As Variant, best As Long
    Set sizes = CreateObject("Scripting.Dictionary")
    For i = 1 To nP
        If RoleKey(pRole(i)) = role And pSize(i) > 0 And pSize(i) < 100 Then sizes(Num(pSize(i))) = sizes(Num(pSize(i))) + pB(i) - pA(i)
    Next
    For Each k In sizes.Keys
        If sizes(k) > best Then best = sizes(k): MainSize = Val(k)
    Next
End Function

' The item for another role a style is also used in ("" when that role has none).
Private Function SameItem(ByVal role As String, ByVal prop As String) As String
    Select Case prop
        Case "size": If role <> "heading" And role <> "skip" Then SameItem = role & " size"
        Case "lines": If role = "body" Or role = "table" Then SameItem = role & " lines"
        Case Else
            If role = "body" Or role = "caption" Then SameItem = role & " after"
    End Select
End Function

' The value a style may take for one role: never tighter than any other role it is used in allows; -1: leave it alone.
Private Function StyleTo(ByVal nm As String, ByVal role As String, ByVal prop As String, ByVal target As Double) As Double
    Dim k As Variant, it As String, v As Double
    StyleTo = target
    For Each k In mSty(nm)("roles").Keys
        If CStr(k) <> role Then
            it = SameItem(CStr(k), prop)
            If Len(it) = 0 Then StyleTo = -1: Exit Function
            v = ToOf(it)
            If v < 0 Then StyleTo = -1: Exit Function
            If v > StyleTo Then StyleTo = v
        End If
    Next
End Function

Private Sub AddTarget(ByVal x As Object, ByVal kind As String, ByVal ref As Variant, ByVal prop As String, ByVal was As Double, ByVal v As Double)
    Dim t As Object
    Set t = CreateObject("Scripting.Dictionary")
    t("kind") = kind: t("prop") = prop: t("was") = was: t("to") = v
    If IsObject(ref) Then Set t("ref") = ref Else t("ref") = ref
    x("targets").Add t
    If was < x("lo") Then x("lo") = was
    If was > x("hi") Then x("hi") = was
End Sub

Private Function NewFix(ByVal key As String, ByVal item As String, ByVal label As String) As Object
    Dim x As Object
    Set x = CreateObject("Scripting.Dictionary")
    x("key") = key: x("item") = item: x("label") = label: x("ticked") = False: x("save") = 0#
    x("lo") = 1E+30: x("hi") = -1#
    Set x("targets") = New Collection
    Set NewFix = x
End Function

Private Sub KeepFix(ByVal x As Object, ByVal row As Object, ByVal target As Double)
    Dim unit As String
    If x("targets").Count = 0 Then Exit Sub
    unit = F(row, "unit")
    x("change") = IIf(Abs(x("hi") - x("lo")) < NEAR, "", Num(x("lo")) & " to ") & Amount(x("hi"), unit) & ", to " & Amount(target, unit)
    x("says") = Said(row)
    mFixes.Add x
End Sub

Private Function Said(ByVal row As Object) As String
    If Len(F(row, "says")) = 0 Then
        Said = "No RFP rule found"
    Else
        Said = F(row, "says") & IIf(Len(F(row, "where")) > 0, " (" & F(row, "where") & ")", "")
    End If
End Function

Private Sub Tight(ByVal what As String, ByVal i As Long)
    AddHand "RFP", what, pA(i), pB(i)
End Sub

Private Sub AddHand(ByVal grp As String, ByVal what As String, ByVal a As Long, ByVal b As Long)
    Dim x As Object, n As Long
    For Each x In mByHand
        If x("what") = what Then n = n + 1
    Next
    If n >= 200 Then Exit Sub
    Set x = CreateObject("Scripting.Dictionary")
    x("key") = "h" & (mByHand.Count + 1): x("grp") = grp: x("what") = what
    Set x("rng") = mDoc.Range(a, b)
    x("page") = PageOfPos(a)
    x("words") = Left$(Flat(mDoc.Range(a, IIf(b > a + 90, a + 90, b)).Text), 80)
    mByHand.Add x
End Sub

Private Function TextWide(ByVal pos As Long) As Single
    With mDoc.Range(pos, pos).Sections(1).PageSetup
        TextWide = .PageWidth - .LeftMargin - .RightMargin
    End With
End Function

Private Function TextHigh() As Single
    With mDoc.Range(mStart(mLastIn), mStart(mLastIn)).Sections(1).PageSetup
        TextHigh = .PageHeight - .TopMargin - .BottomMargin
    End With
End Function

' About how high a paragraph is, in points: for the "saves about" only. Word's own count settles it after the fix.
Private Function High(ByVal i As Long, ByVal wide As Single, ByVal size As Single, ByVal lin As Single) As Double
    Dim n As Double
    If size <= 0 Or size > 100 Then size = 11
    If lin <= 0 Then lin = 1
    n = (pB(i) - pA(i)) * size * 0.47 / wide
    If n <> Int(n) Then n = Int(n) + 1
    If n < 1 Then n = 1
    High = n * size * 1.17 * lin
End Function

Private Sub Estimate(ByVal x As Object, ByVal prop As String, ByVal i As Long, ByVal v As Double, ByVal wide As Single)
    Dim was As Double, d As Double
    was = ParaProp(i, prop)
    If was <= v Or was > 1000 Then Exit Sub
    Select Case prop
        Case "size": d = High(i, wide, was, pLin(i)) - High(i, wide, v, pLin(i))
        Case "lines": d = High(i, wide, pSize(i), was) - High(i, wide, pSize(i), v)
        Case Else: d = was - v
    End Select
    If pRole(i) = "table" Then d = d / 3                 ' cells sit side by side
    If d > 0 Then x("save") = x("save") + d
End Sub

Private Sub ListFixes()
    Dim row As Object, item As String, role As String, target As Double, x As Object, h As Object, nm As Variant, prop As Variant
    Dim v As Double, st As Object, was As Double, i As Long, main As Single, at As Double, wide As Single, high1 As Double
    Dim sec As Object, s As Long, tos As Object, olds As Object
    Set mFixes = New Collection
    mNot = ""
    If mLastIn = 0 Then Exit Sub
    wide = TextWide(mStart(mLastIn))
    high1 = TextHigh()
    For Each row In SKW_Rows("Page fit")
        SKW_Pulse
        item = LCase$(F(row, "item"))
        target = -1
        If Len(F(row, "to")) > 0 Then target = Val(F(row, "to"))
        If F(row, "unit") = "font" Then
            ' read by FontsAndMinimums: a font is a warning, never a fix
        ElseIf Left$(item, 7) = "margin " Then
            If target > 0 Then
                Set x = NewFix(item, item, F(row, "label"))
                s = 0
                For Each sec In mDoc.Sections
                    s = s + 1
                    If Counts(sec.Range.Start) Or Counts(sec.Range.End - 1) Then
                        was = GetProp("margin", sec, Mid$(item, 8))
                        If was > target + 0.02 Then
                            AddTarget x, "margin", s, Mid$(item, 8), was, target
                            If item = "margin top" Or item = "margin bottom" Then
                                x("save") = x("save") + (was - target) * 72 / high1 * PagesOf(sec) * high1
                            Else
                                x("save") = x("save") + (was - target) * 72 / wide * PagesOf(sec) * high1
                            End If
                        End If
                    End If
                Next
                x("save") = Round(x("save") / high1, 1)
                KeepFix x, row, target
            End If
        ElseIf target >= 0 Then
            role = Left$(item, InStr(item, " ") - 1)
            main = MainSize(role)
            Set x = NewFix(item, item, F(row, "label"))
            Set h = NewFix("hand " & item, item, F(row, "label") & ", set by hand")
            For Each prop In PropsOf(item)
                Set tos = CreateObject("Scripting.Dictionary")
                Set olds = CreateObject("Scripting.Dictionary")
                For Each nm In mSty.Keys
                    If mSty(nm)("roles").Exists(role) Then
                        Set st = SKW_GetStyle(mDoc, CStr(nm))
                        If Not st Is Nothing Then
                            v = StyleTo(CStr(nm), role, CStr(prop), target)
                            was = GetProp("style", st, CStr(prop))
                            tos(nm) = v: olds(nm) = was
                            If v >= 0 And was > v + NEAR And was < 1000 Then
                                If prop <> "size" Or was <= main + 1 + NEAR Then AddTarget x, "style", CStr(nm), CStr(prop), was, v
                            End If
                        End If
                    End If
                Next
                For i = 1 To nP
                    If RoleKey(pRole(i)) = role And pMark(i) <> "empty" Then
                        If Counts(pA(i)) Then
                            at = ParaProp(i, CStr(prop))
                            If at > target + NEAR And at < 1000 And (prop <> "size" Or at <= main + 1 + NEAR) Then
                                was = at
                                If olds.Exists(pSty(i)) Then was = olds(pSty(i))
                                If Abs(at - was) > NEAR Then
                                    AddTarget h, "hand", mDoc.Range(pA(i), pB(i)), CStr(prop), at, target
                                    Estimate h, CStr(prop), i, target, wide
                                ElseIf tos.Exists(pSty(i)) Then
                                    If tos(pSty(i)) >= 0 Then
                                        Estimate x, CStr(prop), i, tos(pSty(i)), wide
                                    Else
                                        ' its style is also used where this value is not allowed: the paragraphs can still be set
                                        AddTarget h, "hand", mDoc.Range(pA(i), pB(i)), CStr(prop), at, target
                                        Estimate h, CStr(prop), i, target, wide
                                    End If
                                End If
                            End If
                        End If
                    End If
                Next
            Next
            x("save") = Round(x("save") / high1, 1)
            h("save") = Round(h("save") / high1, 1)
            KeepFix x, row, target
            If h("targets").Count > 0 Then h("label") = h("label") & " (" & h("targets").Count & " place" & IIf(h("targets").Count = 1, "", "s") & ")"
            KeepFix h, row, target
            If x("targets").Count = 0 And h("targets").Count = 0 And mSty.Count > 0 And HasRole(role) Then
                If Len(F(row, "least")) > 0 And Abs(target - Val(F(row, "least"))) < NEAR Then
                    NotOffered LCase$(F(row, "label")) & " is already at the RFP's minimum, " & Amount(target, F(row, "unit"))
                Else
                    NotOffered LCase$(F(row, "label")) & " is already at " & Amount(target, F(row, "unit"))
                End If
            End If
        ElseIf HasRole(Left$(item, InStr(item, " ") - 1)) Then
            If Len(F(row, "says")) > 0 Then
                NotOffered LCase$(F(row, "label")) & ": the RFP's rule could not be read as a number (" & F(row, "says") & ")"
            Else
                NotOffered LCase$(F(row, "label")) & ": no RFP rule found and no page-limited value on Rules"
            End If
        End If
    Next
End Sub

Private Sub NotOffered(ByVal s As String)
    mNot = mNot & IIf(Len(mNot) > 0, "; ", "") & s
End Sub

Private Function HasRole(ByVal role As String) As Boolean
    Dim k As Variant
    For Each k In mSty.Keys
        If mSty(k)("roles").Exists(role) Then HasRole = True: Exit Function
    Next
End Function

Private Function PagesOf(ByVal sec As Object) As Long
    Dim i As Long
    For i = PageOfPos(sec.Range.Start) To PageOfPos(sec.Range.End - 1)
        If Len(mOut(i)) = 0 Then PagesOf = PagesOf + 1
    Next
End Function

' ---------------------------------------------------------------------
' Where else space is going, and what is tighter than the RFP allows: by hand, each with Show
' ---------------------------------------------------------------------
Private Function LeastOf(ByVal item As String) As Double
    Dim r As Object
    Set r = FitRow(item)
    LeastOf = -1
    If r Is Nothing Then Exit Function
    If Len(F(r, "least")) > 0 And F(r, "unit") <> "font" Then LeastOf = Val(F(r, "least"))
End Function

Private Sub ListByHand()
    Dim i As Long, role As String, v As Double, f1 As Object, y As Single, t As Object, a As Long, b As Long, side As Variant
    Dim sec As Object, words As Long, r1 As Long, fn As String
    Set mByHand = New Collection
    ' Tighter than the RFP allows comes first.
    For i = 1 To nP
        SKW_Pulse
        role = RoleKey(pRole(i))
        If role <> "skip" And pMark(i) <> "empty" Then
            If Counts(pA(i)) Then
                If Len(pTight(i)) > 0 Then Tight pTight(i), i
                If pLin(i) = -1 And (role = "body" Or role = "table") Then Tight "Line spacing set to Exactly", i
                v = LeastOf(role & " size")
                If v > 0 And pSize(i) > 0 And pSize(i) < v - NEAR Then Tight "Smaller than the RFP allows (" & Num(pSize(i)) & " pt)", i
                v = LeastOf(role & " lines")
                If v > 0 And pLin(i) > 0 And pLin(i) < v - NEAR Then Tight "Lines closer than the RFP allows (" & Num(pLin(i)) & ")", i
                Set f1 = FitRow(role & " font")
                If Not f1 Is Nothing Then
                    If Len(F(f1, "least")) > 0 Then
                        fn = mDoc.Range(pA(i), pB(i)).Font.Name
                        If Len(fn) > 0 And Left$(fn, 1) <> "+" And InStr(1, F(f1, "least"), fn, vbTextCompare) = 0 Then Tight "Font the RFP does not list (" & fn & ")", i
                    End If
                End If
            End If
        End If
    Next
    v = LeastOf("body after")
    If v > 0 Then
        For i = 1 To nP - 1
            If pRole(i) = "body" And pRole(i + 1) = "body" And pMark(i) = "" And pMark(i + 1) = "" Then
                If pAft(i) < v - NEAR And pBef(i + 1) < v - NEAR And Counts(pA(i)) Then Tight "Paragraphs closer than the RFP allows (" & Num(IIf(pAft(i) > pBef(i + 1), pAft(i), pBef(i + 1))) & " pt)", i
            End If
        Next
    End If
    For Each side In Array("top", "bottom", "left", "right")
        v = LeastOf("margin " & side)
        If v > 0 Then
            For Each sec In mDoc.Sections
                If Counts(sec.Range.Start) Or Counts(sec.Range.End - 1) Then
                    If GetProp("margin", sec, CStr(side)) < v - 0.02 Then AddHand "RFP", UCase$(Left$(side, 1)) & Mid$(side, 2) & " margin narrower than the RFP allows (" & Num(GetProp("margin", sec, CStr(side))) & " in)", sec.Range.Start, sec.Range.Start + 1
                End If
            Next
        End If
    Next
    ' Half-empty pages: more than half of the text area below the last line is unused.
    For i = 1 To mPages
        If Len(mOut(i)) = 0 And i <> mLastIn Then
            y = DownPage(PageEnd(i))
            If y < 0.5 Then AddHand "space", "Page about " & Format$((1 - y) * 100, "0") & "% empty", mStart(i), mStart(i + 1)
        End If
    Next
    For i = 1 To nP
        If Len(pMark(i)) > 0 Then
            If Counts(pA(i)) Then AddHand "space", IIf(pMark(i) = "empty", "Empty paragraph", "Forced page break"), pA(i), pB(i)
        End If
    Next
    For Each t In mDoc.Tables
        SKW_Pulse
        a = t.Range.Start: b = t.Range.End - 1
        If PageOfPos(a) <> PageOfPos(b) And Counts(a) Then
            On Error Resume Next
            r1 = MIXED
            r1 = t.Rows.AllowBreakAcrossPages
            On Error GoTo 0
            If r1 = 0 Then AddHand "space", "Table whose rows cannot break", a, a + 1
        End If
    Next
    For i = 1 To nP
        SKW_Pulse
        If pRole(i) = "body" And pB(i) - pA(i) > 80 Then
            If Counts(pB(i) - 1) Then
                words = LastWords(i)
                If words > 0 Then AddHand "space", "Short last line", pB(i) - 1 - words, pB(i)
            End If
        End If
    Next
End Sub

' The characters of the paragraph's last one or two words when they are alone on its last line; else 0.
Private Function LastWords(ByVal i As Long) As Long
    Dim t As String, c As Long, y1 As Single, y2 As Single, e As Long
    e = pB(i) - 1
    t = mDoc.Range(e - 60, e).Text
    If Len(t) <> 60 Then Exit Function                ' a field or a picture there: positions and text do not line up
    t = RTrim$(t)
    c = InStrRev(t, " ")
    If c < 2 Then Exit Function
    c = InStrRev(t, " ", c - 1)
    If c < 2 Then Exit Function
    On Error Resume Next
    y1 = -1: y2 = -1
    y1 = mDoc.Range(e - 60 + c - 2, e - 60 + c - 2).Information(wdVerticalPositionRelativeToPage)
    y2 = mDoc.Range(e - 60 + Len(t) - 1, e - 60 + Len(t) - 1).Information(wdVerticalPositionRelativeToPage)
    If y1 >= 0 And y2 >= 0 And Abs(y2 - y1) > 3 Then LastWords = 60 - c
End Function

' ---------------------------------------------------------------------
' The scan
' ---------------------------------------------------------------------
Private Sub ReadAll()
    ReadParagraphs
    ReadHeads
    CountPages
    ListFixes
    ListByHand
End Sub

' Reads the document in front (first) or the one the window is open on. Changes nothing. Returns "" or why it could not.
Public Function SKW_PfScan(Optional ByVal first As Boolean = True, Optional ByVal limitRow As Long = 0) As String
    Dim msg As String
    If Documents.Count = 0 Then SKW_PfScan = "Open a document first.": Exit Function
    If first Or mDoc Is Nothing Then
        Set mDoc = ActiveDocument
        Set mDone = New Collection
        SKW_PfUseLimit limitRow
    ElseIf Not StillOpen() Then
        SKW_PfScan = "The document this window was opened for is closed. Close this window and open it again."
        Exit Function
    End If
    msg = SKW_Begin("Fit to page limit", False)
    If Len(msg) > 0 Then SKW_PfScan = msg: Exit Function
    On Error GoTo Fail
    ReadAll
    SKW_Finish
    KeepCount
    Exit Function
Fail:
    SKW_PfScan = "Word could not read the document (" & Err.Description & ")."
    SKW_Finish
End Function

Private Function StillOpen() As Boolean
    Dim s As String
    On Error Resume Next
    s = mDoc.FullName
    If Err.Number = 0 Then mDoc.Activate
    StillOpen = (Err.Number = 0)
End Function

' The fixes, one line each: key|label|change|what the RFP says|about how much it saves|ticked.
Public Function SKW_PfFixes() As String
    Dim x As Object, s As String, sv As String
    If mFixes Is Nothing Then Exit Function
    For Each x In mFixes
        sv = IIf(x("save") < 0.1, "under 0.1", "about " & Num(x("save"), 1))
        s = s & IIf(Len(s) > 0, vbLf, "") & x("key") & "|" & Replace(x("label"), "|", "/") & "|" & x("change") & "|" & Replace(x("says"), "|", "/") & "|" & sv & "|" & IIf(x("ticked"), "1", "0")
    Next
    SKW_PfFixes = s
End Function

Public Function SKW_PfNotOffered() As String
    If SKW_Rows("Page fit").Count = 0 Then
        SKW_PfNotOffered = "No sizes or spacing to compare: link the effort's folder, and have Stationkeeper 4.301.0 or later open on the effort once."
    ElseIf Len(mNot) > 0 Then
        SKW_PfNotOffered = "Not offered: " & mNot & "."
    End If
End Function

' The by-hand list, one line each: key|what|page|words.
Public Function SKW_PfByHand() As String
    Dim x As Object, s As String
    If mByHand Is Nothing Then Exit Function
    For Each x In mByHand
        s = s & IIf(Len(s) > 0, vbLf, "") & x("key") & "|" & Replace(x("what"), "|", "/") & "|" & x("page") & "|" & Replace(x("words"), "|", "/")
    Next
    SKW_PfByHand = s
End Function

Public Sub SKW_PfTick(ByVal key As String, ByVal onOff As Boolean)
    Dim x As Object
    If mFixes Is Nothing Then Exit Sub
    For Each x In mFixes
        If x("key") = key Then x("ticked") = onOff
    Next
End Sub

Public Function SKW_PfTickedCount() As Long
    Dim x As Object
    If mFixes Is Nothing Then Exit Function
    For Each x In mFixes
        If x("ticked") Then SKW_PfTickedCount = SKW_PfTickedCount + 1
    Next
End Function

Public Function SKW_PfDoneCount() As Long
    If Not mDone Is Nothing Then SKW_PfDoneCount = mDone.Count
End Function

Public Function SKW_PfShow(ByVal key As String) As String
    Dim x As Object
    On Error GoTo Fail
    For Each x In mByHand
        If x("key") = key Then
            mDoc.Activate
            x("rng").Select
            mDoc.ActiveWindow.ScrollIntoView x("rng"), True
            SKW_PfShow = "Shown: " & x("what") & " (page " & x("page") & " of the file)."
            Exit Function
        End If
    Next
    SKW_PfShow = "Pick a row first."
    Exit Function
Fail:
    SKW_PfShow = "Word could not go to it (" & Err.Description & "). Press Count Again."
End Function

' ---------------------------------------------------------------------
' Sections against their page budget, for the volume lead
' ---------------------------------------------------------------------
Private Function Bare(ByVal s As String) As String
    Bare = LCase$(Trim$(Re("^\s*(?:section\s+|volume\s+)?(?:[0-9]+(?:\.[0-9]+)*|[a-z](?:\.[0-9]+)+|[ivx]+)[.:)]?\s+").Replace(Flat(s), "")))
End Function

' One line each: "Technical Approach|31.4|30|1.4 over".
Public Function SKW_PfSections() As String
    Dim r As Object, i As Long, j As Long, h As Object, a As Double, b As Double, n As Double, s As String, e As Long, lim As Double
    If mHeads Is Nothing Then Exit Function
    For Each r In SKW_Rows("Page budgets")
        If Len(F(r, "volume")) = 0 Or mRow = 0 Or SKW_PfMatches(mVolume, F(r, "volume")) Or StrComp(mVolume, F(r, "volume"), vbTextCompare) = 0 Or LCase$(mVolume) = "proposal" Then
            For i = 1 To mHeads.Count
                Set h = mHeads(i)
                If Bare(h("text")) = Bare(F(r, "heading")) And Len(Bare(h("text"))) > 0 Then
                    e = mDoc.Content.End - 1
                    For j = i + 1 To mHeads.Count
                        If mHeads(j)("level") <= h("level") Then e = mHeads(j)("rng").Start - 1: Exit For
                    Next
                    a = CountedTo(h("rng").Start, True)
                    b = CountedTo(e, False)
                    n = Round(b - a, 1)
                    If n < 0 Then n = 0
                    lim = Val(F(r, "pages"))
                    s = s & IIf(Len(s) > 0, vbLf, "") & Replace(h("text"), "|", "/") & "|" & Num(n, 1) & "|" & Num(lim, 1) & "|" & _
                        IIf(Round(n - lim, 1) > 0, Num(n - lim, 1) & " over", IIf(Round(n - lim, 1) = 0, "at its budget", Num(lim - n, 1) & " to spare"))
                    Exit For
                End If
            Next
        End If
    Next
    SKW_PfSections = s
End Function

' ---------------------------------------------------------------------
' Tighten Ticked and Undo Last Fix
' ---------------------------------------------------------------------
Private Function Sig(ByVal x As Object) As String
    Dim t As Object, s As String
    s = x("key") & ":" & x("change")
    For Each t In x("targets")
        If t("kind") = "hand" Then
            s = s & ";" & t("ref").Start & t("prop") & Num(t("was"))
        Else
            s = s & ";" & t("ref") & t("prop") & Num(t("was"))
        End If
    Next
    Sig = s
End Function

Private Function TargetObj(ByVal t As Object) As Object
    Select Case t("kind")
        Case "style": Set TargetObj = mDoc.Styles(t("ref"))
        Case "margin": Set TargetObj = mDoc.Sections(t("ref"))
        Case Else: Set TargetObj = t("ref")
    End Select
End Function

' One fix. A style based on a changed one keeps the value it had: only what the line names is changed.
Private Sub Apply(ByVal x As Object)
    Dim t As Object, nm As Variant, prop As Variant, was As Object, st As Object, mine As Object, isStyle As Boolean, v As Double, names As Object
    Set was = CreateObject("Scripting.Dictionary")
    Set mine = CreateObject("Scripting.Dictionary")
    For Each t In x("targets")
        If t("kind") = "style" Then mine(LCase$(t("ref")) & "|" & t("prop")) = 1: isStyle = True
    Next
    If isStyle Then
        Set names = CreateObject("Scripting.Dictionary")
        names.CompareMode = vbTextCompare
        For Each nm In mSty.Keys: names(nm) = 1: Next
        ' the page's own parts are not in the main text, and a taller header would take room from it
        For Each nm In Array(wdStyleHeader, wdStyleFooter, wdStyleFootnoteText, wdStyleEndnoteText)
            names(mDoc.Styles(nm).NameLocal) = 1
        Next
        For Each nm In names.Keys
            Set st = SKW_GetStyle(mDoc, CStr(nm))
            If Not st Is Nothing Then
                For Each prop In PropsOf(x("item"))
                    was(nm & "|" & prop) = GetProp("style", st, CStr(prop))
                Next
            End If
        Next
    End If
    For Each t In x("targets")
        SetProp t("kind"), TargetObj(t), t("prop"), t("to")
    Next
    For Each nm In was.Keys
        If Not mine.Exists(LCase$(nm)) Then
            Set st = mDoc.Styles(Split(nm, "|")(0))
            v = was(nm)
            If Abs(GetProp("style", st, Split(nm, "|")(1)) - v) > NEAR And v >= 0 And v < 1000 Then
                If Not (Split(nm, "|")(1) = "lines" And v <= 0) Then SetProp "style", st, Split(nm, "|")(1), v
            End If
        End If
    Next
End Sub

' Do the fix's places hold these values now ("was" before it, "to" after)?
Private Function Holds(ByVal targets As Collection, ByVal which As String) As Boolean
    Dim t As Object
    On Error GoTo No
    For Each t In targets
        If Abs(GetProp(t("kind"), TargetObj(t), t("prop")) - t(which)) > NEAR Then Exit Function
    Next
    Holds = True
No:
End Function

Public Function SKW_PfTighten() As String
    Dim keep As Object, x As Object, msg As String, before As Double, n As Long, track As Boolean, d As Object, todo As New Collection, bad As Object, again As String
    If mFixes Is Nothing Then SKW_PfTighten = "Nothing is listed yet.": Exit Function
    If SKW_PfTickedCount() = 0 Then SKW_PfTighten = "Tick what to tighten first.": Exit Function
    If Not StillOpen() Then SKW_PfTighten = "The document this window was opened for is closed. Close this window and open it again.": Exit Function
    If mDoc.ProtectionType <> wdNoProtection Then SKW_PfTighten = "This document is protected, so nothing was changed. Take the protection off (Review, Restrict Editing) and try again.": Exit Function
    Set keep = CreateObject("Scripting.Dictionary")
    For Each x In mFixes
        If x("ticked") Then keep(Sig(x)) = 1
    Next
    ' The list must still be the document's: a person can type while the window is open.
    msg = SKW_PfScan(False)
    If Len(msg) > 0 Then SKW_PfTighten = msg: Exit Function
    For Each x In mFixes
        If keep.Exists(Sig(x)) Then x("ticked") = True: todo.Add x
    Next
    If todo.Count <> keep.Count Then
        SKW_PfTighten = "The document changed since the list was made, so it is made again and nothing was changed. Check the ticks and press Tighten Ticked again."
        Exit Function
    End If
    before = mCounted
    track = mDoc.TrackRevisions
    For Each x In todo
        msg = SKW_Begin(x("label"), True)
        If Len(msg) > 0 Then Exit For
        On Error GoTo Fail
        mDoc.TrackRevisions = False
        Apply x
        mDoc.TrackRevisions = track
        On Error GoTo 0
        SKW_Finish
        n = n + 1
        Set d = CreateObject("Scripting.Dictionary")
        d("label") = x("label")
        Set d("targets") = x("targets")
        mDone.Add d
    Next
    GoTo Counted
PutBack:
    On Error Resume Next
    mDoc.TrackRevisions = track
    SKW_Finish
    If Not Holds(bad("targets"), "was") Then mDoc.Undo 1
    If Holds(bad("targets"), "was") Then msg = msg & "; that one was put back." Else msg = msg & "; press Ctrl+Z once to put that one back."
    On Error GoTo 0
Counted:
    again = SKW_PfScan(False)
    If n = 0 Then SKW_PfTighten = msg: Exit Function
    SKW_PfTighten = Num(before, 1) & " to " & OverLine(mCounted) & ". Counted again by Word. " & IIf(n = 1, "One fix", n & " fixes") & _
        IIf(before - mCounted > 0.04, " saved " & Num(before - mCounted, 1) & ".", " made no difference to the count.") & _
        IIf(Len(msg) > 0, " " & msg, "") & IIf(Len(again) > 0, " " & again, "")
    Exit Function
Fail:
    msg = "Word stopped at " & x("label") & " (" & Err.Description & ")"
    Set bad = x
    Resume PutBack
End Function

' The last fix made in this window, taken back with Word's own Undo. When something else was done since, Word's Undo would
' take that back instead, so it is put forward again and nothing is undone.
Public Function SKW_PfUndo() As String
    Dim d As Object, before As Double, msg As String
    If SKW_PfDoneCount() = 0 Then SKW_PfUndo = "No fix to undo.": Exit Function
    If Not StillOpen() Then SKW_PfUndo = "The document this window was opened for is closed.": Exit Function
    Set d = mDone(mDone.Count)
    before = mCounted
    If Holds(d("targets"), "was") And Not Holds(d("targets"), "to") Then
        mDone.Remove mDone.Count
        msg = SKW_PfScan(False)
        SKW_PfUndo = d("label") & " was already undone. " & OverLine(mCounted) & "."
        Exit Function
    End If
    On Error Resume Next
    mDoc.Undo 1
    On Error GoTo 0
    If Not Holds(d("targets"), "was") Then
        On Error Resume Next
        mDoc.Redo 1
        On Error GoTo 0
        SKW_PfUndo = "The document was edited after this fix, so it was not undone and your edits are kept. Press Ctrl+Z in the document to go back past them."
        Exit Function
    End If
    mDone.Remove mDone.Count
    msg = SKW_PfScan(False)
    SKW_PfUndo = "Undone: " & d("label") & ". " & Num(before, 1) & " to " & OverLine(mCounted) & ". Counted again by Word." & IIf(Len(msg) > 0, " " & msg, "")
End Function

' ---------------------------------------------------------------------
' The last count, kept with the effort's data for the app: page_count_word.json, one entry per document. Only when the
' document is in an effort's folder or an effort is linked, and a limit is in use. The app's own files are never written.
' ---------------------------------------------------------------------
Private Function Q(ByVal s As String) As String
    Dim i As Long, c As Long, o As String
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1)) And &HFFFF&
        If c = 34 Or c = 92 Then
            o = o & "\" & ChrW(c)
        ElseIf c < 32 Then
            o = o & " "
        Else
            o = o & Mid$(s, i, 1)
        End If
    Next
    Q = """" & o & """"
End Function

Private Function Entry(ByVal document As String, ByVal volume As String, ByVal pages As String, ByVal limit As String, ByVal how As String, ByVal at As String) As String
    Entry = "{""document"": " & Q(document) & ", ""volume"": " & Q(volume) & ", ""pages"": " & pages & ", ""limit"": " & limit & ", ""limit_by"": " & Q(how) & ", ""at"": " & Q(at) & "}"
End Function

Private Sub KeepCount()
    Dim dd As String, p As String, data As Object, a As Variant, s As String
    If mLimit = 0 Or mRow = 0 Then Exit Sub
    On Error GoTo Quiet
    dd = SKW_XsDataDir(mDoc)
    If Len(dd) = 0 Then Exit Sub
    p = dd & "\" & COUNT_FILE
    If Len(Dir$(p)) > 0 Then Set data = SKW_Json(SKW_ReadUtf8(p))
    If Not data Is Nothing Then
        If TypeName(data("counts")) = "Collection" Then
            For Each a In data("counts")
                If StrComp(F(a, "document"), mDoc.Name, vbTextCompare) <> 0 And Len(F(a, "document")) > 0 Then
                    s = s & Entry(F(a, "document"), F(a, "volume"), Num(CDbl(a("pages")), 1), Num(CDbl(a("limit")), 0), F(a, "limit_by"), F(a, "at")) & ", "
                End If
            Next
        End If
    End If
    s = s & Entry(mDoc.Name, mVolume, Num(mCounted, 1), CStr(mLimit), mBy, Format$(Now, "yyyy-mm-dd hh:nn:ss"))
    SKW_WriteUtf8 p, "{""format"": 1, ""counts"": [" & s & "]}"
Quiet:
End Sub

' ---------------------------------------------------------------------
' The tool
' ---------------------------------------------------------------------

' Counts this volume against its page limit, leaving out the pages the limit does not count, and lists what takes room: sizes and spacing looser than the RFP and Rules need (tick and press Tighten Ticked), and half-empty pages, empty paragraphs, short last lines and tables to look at by hand. Changes nothing until you press Tighten Ticked; Undo Last Fix goes back one fix at a time.
Public Sub FitToPageLimit()
    Dim msg As String
    If Documents.Count = 0 Then SKW_Say "Open a document first.": Exit Sub
    If SKW_IsQuiet() Then Exit Sub
    msg = SKW_PfScan()
    If Len(msg) > 0 Then SKW_Say msg: Exit Sub
    frmSKWPageFit.Show vbModeless
End Sub
