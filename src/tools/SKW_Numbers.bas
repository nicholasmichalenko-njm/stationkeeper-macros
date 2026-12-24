Attribute VB_Name = "SKW_Numbers"
' =====================================================================
' Stationkeeper Tools: Update Field Codes (1.66.0 as Fix Numbers, open item 269, QP-5; his name for it, 2026-12-24).
' The macro keeps the name FixNumbers, because pins and shortcuts are kept by it.
'   FixNumbers        one button: typed captions become fields, caption and page numbers follow Formatting, then every
'                     field, cross-reference and list is refreshed. What could not be fixed is listed.
' It also runs before the tools make a PDF. A document on the effort's template (SKW_OnTemplate) is repaired; on any other
' document the fields already there are refreshed and their form is left alone, which is what Safe Update All Fields did; that tool
' is this one since 1.67.0. Fields that pull in outside files are kept as they are.
' The steps are in SKW_RunNumbers, one line each, in order. A repair that must come before the refresh goes in there.
' =====================================================================
Option Explicit

Private mSaid As String                 ' the last run, for its window (frmSKWNumbers)
Private mLeft As Collection
Private mDone As Collection
Private mDoc As Object

' Makes every number right: typed captions become fields, caption and page numbers follow the effort's Formatting, and lists and cross-references are refreshed. A reference whose caption or heading was moved or retyped is pointed to it again. Fields that pull in outside files are kept as they are. Lists what it put right and what it could not fix. One Ctrl+Z undoes it.
Public Sub FixNumbers()
    SKW_NumbersShown
End Sub

' Runs it and shows what it did: a window when there is a list (1.68.0), with Choose Now for references only the person can place.
Public Sub SKW_NumbersShown(Optional ByVal x As Long = 0)
    Dim msg As String
    If SKW_IsQuiet() Then SKW_Show SKW_FixNumbers(): Exit Sub
    Set SKW_LastReport = Nothing
    Set mLeft = New Collection
    Set mDone = New Collection
    msg = SKW_NumbersNow(mLeft, mDone)
    If mLeft.Count + mDone.Count = 0 Then SKW_Show msg: Exit Sub
    mSaid = msg
    Set mDoc = ActiveDocument
    SKW_ProgressDone
    frmSKWNumbers.Show vbModeless
    frmSKWNumbers.StartOn
End Sub

' ---- what the window shows
Public Function SKW_NmSaid() As String
    SKW_NmSaid = mSaid
End Function

' A line each, those left to look at first: what, page, words, and what was done or why it was left, with a tab between.
Public Function SKW_NmRows() As String
    Dim x As Variant
    For Each x In mLeft
        SKW_NmRows = SKW_NmRows & "Left" & vbTab & OneRow(x) & vbCr
    Next
    For Each x In mDone
        SKW_NmRows = SKW_NmRows & "Put right" & vbTab & OneRow(x) & vbCr
    Next
    If Len(SKW_NmRows) > 0 Then SKW_NmRows = Left$(SKW_NmRows, Len(SKW_NmRows) - 1)
End Function

Private Function OneRow(ByVal x As Variant) As String
    Dim i As Long
    For i = 0 To 3
        OneRow = OneRow & IIf(i > 0, vbTab, "") & Replace(Replace(CStr(x(i)), vbTab, " "), vbCr, " ")
    Next
End Function

' How many references were left for the person to place.
Public Function SKW_NmUnsure() As Long
    Dim x As Variant
    For Each x In mLeft
        If x(0) = "Cross-reference" Or x(0) = "Link" Then SKW_NmUnsure = SKW_NmUnsure + 1
    Next
End Function

' Choose Now: the Cross-references window on those to look at. Returns why it could not open, or "".
Public Function SKW_NmChoose() As String
    If Not SKW_RgStillOpen(mDoc) Then SKW_NmChoose = "The document this list is for is closed.": Exit Function
    SKW_CrossRefs "look"
End Function

Public Function SKW_NmReport() As String
    If Not SKW_RgStillOpen(mDoc) Then SKW_NmReport = "The document this list is for is closed.": Exit Function
    Report1 mSaid, mLeft, mDone
    SKW_NmReport = "The report is open as a document."
End Function

Private Sub Report1(ByVal msg As String, ByVal leftOver As Collection, ByVal done As Collection)
    Dim all As New Collection, x As Variant
    For Each x In done
        all.Add x
    Next
    For Each x In leftOver
        all.Add x
    Next
    SKW_Report "Update Field Codes", Replace(msg, vbCr, " ") & IIf(leftOver.Count = 0, "", " What was left is for you to look at."), Array("What", "Page", "Words", "What was done, or why it was left"), all
End Sub

' The same with a report in place of the window, for tests and sets.
Public Function SKW_FixNumbers() As String
    Dim msg As String, leftOver As New Collection, done As New Collection
    Set SKW_LastReport = Nothing
    msg = SKW_NumbersNow(leftOver, done)
    If leftOver.Count + done.Count > 0 Then
        Report1 msg, leftOver, done
        msg = msg & vbCr & "The list is open."
    End If
    SKW_FixNumbers = msg
End Function

' The whole run on the document in front, as one Undo step. Returns what it did in words; leftOver gets
' (what, page, words, why) for each thing it could not fix; done the same for each lost reference it put right.
Public Function SKW_NumbersNow(ByVal leftOver As Collection, Optional ByVal done As Collection) As String
    Dim nRefs As Long, nKept As Long, d As Object, msg As String, track As Boolean, fixedCaps As Long, fixedPages As Long, nFields As Long, why As String, onIt As Boolean, nTags As Long, nNew As Long
    msg = SKW_Begin("Update field codes", True)
    If Len(msg) > 0 Then SKW_NumbersNow = msg: Exit Function
    Set d = ActiveDocument
    If d.ProtectionType <> wdNoProtection Then SKW_Finish: SKW_NumbersNow = "This document is protected. Nothing was changed.": Exit Function
    track = d.TrackRevisions
    SKW_UndoMark d
    d.TrackRevisions = False
    If done Is Nothing Then Set done = New Collection
    msg = SKW_RunNumbers(d, leftOver, done, onIt, why, fixedCaps, fixedPages, nRefs, nFields, nKept, nTags, nNew)
    On Error Resume Next
    d.TrackRevisions = track
    On Error GoTo 0
    SKW_Finish
    If Len(msg) > 0 Then
        SKW_PutBack d
        SKW_NumbersNow = "Update Field Codes stopped: " & msg & ". The document was put back as it was."
        Exit Function
    End If
    If onIt Then
        msg = Count(fixedCaps, "caption number") & " and " & Count(fixedPages, "section's page numbers") & " fixed."
        If nRefs > 0 Then msg = msg & vbCr & Count(nRefs, "cross-reference") & " put right, to " & PutRight(done) & "."
        If nTags > 0 Then msg = msg & vbCr & Count(nTags, "section tag") & " put back, so Submission Check knows " & IIf(nTags = 1, "that section", "those sections") & " again."
        If nNew > 0 Then msg = msg & vbCr & Count(nNew, "heading") & " tagged as " & IIf(nNew = 1, "a section", "sections") & " of our outline."
    Else
        msg = "Only refreshed; nothing else was changed. " & why
    End If
    msg = msg & vbCr & Count(nFields, "field") & " refreshed, with the lists and cross-references."
    If nKept = 1 Then msg = msg & vbCr & "1 field that pulls in an outside file was kept as it was."
    If nKept > 1 Then msg = msg & vbCr & nKept & " fields that pull in outside files were kept as they were."
    If track Then msg = msg & vbCr & "Track Changes was paused for this, so these are not marked as edits. It is back on."
    msg = msg & vbCr & IIf(leftOver.Count = 0, "Nothing was left to look at.", Count(leftOver.Count, "thing") & " left to look at.")
    SKW_NumbersNow = msg & vbCr & "One Ctrl+Z undoes it."
End Function

' What the references put right point to, each once, three at most.
Private Function PutRight(ByVal done As Collection) As String
    Dim x As Variant, seen As Object, n As Long
    Set seen = CreateObject("Scripting.Dictionary")
    For Each x In done
        If x(0) = "Cross-reference, put right" And Not seen.Exists(x(2)) Then
            seen(x(2)) = True
            n = n + 1
            If n <= 3 Then PutRight = PutRight & IIf(n > 1, "; ", "") & x(2)
        End If
    Next
    If n > 3 Then PutRight = PutRight & "; and " & (n - 3) & " more"
End Function

Private Function Count(ByVal n As Long, ByVal what As String) As String
    If n = 1 Then
        Count = "1 " & what
    ElseIf what = "section's page numbers" Then
        Count = n & " sections' page numbers"
    Else
        Count = n & " " & what & "s"
    End If
End Function

' The steps, in order. Returns why it stopped, or "". onIt: the document is on the effort's template; why: why not.
Public Function SKW_RunNumbers(ByVal d As Object, ByVal leftOver As Collection, ByVal done As Collection, ByRef onIt As Boolean, ByRef why As String, _
                               ByRef fixedCaps As Long, ByRef fixedPages As Long, ByRef nRefs As Long, ByRef nFields As Long, ByRef nKept As Long, ByRef nTags As Long, ByRef nNew As Long) As String
    Dim nParts As Long, nErr As Long, x As Object, codes As Boolean, reasons As Object
    On Error GoTo Fail
    Set reasons = CreateObject("Scripting.Dictionary")
    reasons.CompareMode = vbTextCompare
    codes = d.ActiveWindow.View.ShowFieldCodes
    d.ActiveWindow.View.ShowFieldCodes = False
    onIt = SKW_OnTemplate(d, why)
    If onIt Then
        SKW_Status "Reading the captions..."
        fixedCaps = SKW_NumRepair(d, SKW_CapRules(), leftOver)
        SKW_Status "Reading the page numbers..."
        fixedPages = PageNumbersFix(d, leftOver, done)
    End If
    ' What references point to, before the refresh reads it (1.67.0, SKW_RefMemory).
    SKW_Status "Reading the cross-references..."
    nRefs = SKW_RefRepair(d, onIt, done, leftOver, reasons)
    If onIt Then                                   ' which section each heading is (1.69.0, SKW_Sections)
        SKW_Status "Reading the headings..."
        nTags = SKW_SectionTags(d, done, leftOver, nNew)
    End If
    SKW_RunNumbers = SKW_RefreshFields(d, nFields, nParts, nKept, nErr, leftOver, reasons)
    If Len(SKW_RunNumbers) = 0 Then
        ' A list that grew moves the pages after it, so the page numbers in the lists are read once more.
        For Each x In d.TablesOfContents
            x.UpdatePageNumbers
        Next
        For Each x In d.TablesOfFigures
            x.UpdatePageNumbers
        Next
    End If
    d.ActiveWindow.View.ShowFieldCodes = codes
    Exit Function
Fail:
    SKW_RunNumbers = Err.Description
    If Len(SKW_RunNumbers) = 0 Then SKW_RunNumbers = "Word gave no reason"
    On Error Resume Next
    d.ActiveWindow.View.ShowFieldCodes = codes
End Function

' ---------------------------------------------------------------------
' Page numbers by part, as the app's own fix sets them (prodengine/pe/sections.py)
' ---------------------------------------------------------------------
Private Function StyleCode(ByVal fmt As String) As Long
    Select Case LCase$(fmt)
        Case "upperroman": StyleCode = wdPageNumberStyleUppercaseRoman
        Case "lowerroman": StyleCode = wdPageNumberStyleLowercaseRoman
        Case "upperletter": StyleCode = wdPageNumberStyleUppercaseLetter
        Case "lowerletter": StyleCode = wdPageNumberStyleLowercaseLetter
        Case Else: StyleCode = wdPageNumberStyleArabic
    End Select
End Function

Private Function SepCode(ByVal s As String) As Long
    Select Case LCase$(s)
        Case "period": SepCode = wdSeparatorPeriod
        Case "colon": SepCode = wdSeparatorColon
        Case "emdash": SepCode = wdSeparatorEmDash
        Case "endash": SepCode = wdSeparatorEnDash
        Case Else: SepCode = wdSeparatorHyphen
    End Select
End Function

' The style a section starts with: its first paragraph that holds words or is not plain Normal. "table" for a table.
Private Function FirstStyle(ByVal sec As Object) As String
    Dim p As Object, n As Long, t As String
    For Each p In sec.Range.Paragraphs
        n = n + 1
        If p.Range.Information(wdWithInTable) Then FirstStyle = "table": Exit Function
        t = Trim$(Replace(Replace(p.Range.Text, vbCr, ""), Chr$(12), ""))
        If Len(t) > 0 Or LCase$(SKW_ParaStyleName(p.Range)) <> "normal" Then FirstStyle = SKW_ParaStyleName(p.Range): Exit Function
        If n > 60 Then Exit Function
    Next
End Function

Private Function HasStyle(ByVal styles As Collection, ByVal nm As String) As Boolean
    Dim v As Variant
    For Each v In styles
        If LCase$(CStr(v)) = LCase$(nm) Then HasStyle = True
    Next
End Function

Private Function PageNumbersFix(ByVal d As Object, ByVal leftOver As Collection, ByVal done As Collection) As Long
    Dim parts As Collection, sec As Object, i As Long, k As Long, cur As Long, fs As String, starts As Boolean, chap As Boolean, restart As Boolean
    Dim p As Object, pn As Object, lvl As Long, n As Long, bad As Object, starting As Object, takes() As Long
    Set parts = SKW_DesignRows("page_numbers")
    If parts.Count = 0 Then Exit Function
    Set bad = CreateObject("Scripting.Dictionary")
    Set starting = CreateObject("Scripting.Dictionary")
    ReDim takes(1 To d.Sections.Count)
    For Each sec In d.Sections
        i = i + 1
        takes(i) = -1                          ' -1: no rule for its pages, or a heading Word can't count
        fs = FirstStyle(sec)
        starts = (i = 1)
        For k = cur + 1 To parts.Count             ' a part starts once, and the parts keep their order
            Select Case parts(k)("starts")
                Case "first": chap = (i = 1)
                Case "last": chap = (i > 1 And i = d.Sections.Count And HasStyle(parts(k)("styles"), fs))
                Case Else: chap = HasStyle(parts(k)("styles"), fs)
            End Select
            If chap Then cur = k: starts = True: Exit For
        Next
        If cur = 0 Then Set p = parts(1) Else Set p = parts(cur)
        chap = starts
        If Len(p("chapter_style")) > 0 And LCase$(p("chapter_style")) = LCase$(fs) Then chap = True: starting(sec.Range.Start) = True
        If Len(p("format")) > 0 Then
            lvl = CLng(Val(p("chapter_level")))
            If lvl > 0 Then
                If Not bad.Exists(lvl) Then
                    bad(lvl) = Not SKW_HeadingNumbered(d, lvl)
                    If bad(lvl) Then leftOver.Add SKW_Row("Page numbers", "", "Section " & i, "Heading " & lvl & " is not numbered, and Word makes a page's chapter number from a numbered heading")
                End If
                If bad(lvl) Then lvl = -1
            End If
            takes(i) = lvl
            If lvl >= 0 Then
                restart = (p("restart") = "part" And starts)
                If p("restart") = "each" And chap Then restart = (sec.PageSetup.Orientation = wdOrientPortrait)
                Set pn = sec.Headers(wdHeaderFooterPrimary).PageNumbers
                If SetNumbers(pn, StyleCode(p("format")), restart, CLng(Val(p("start_at"))), lvl, SepCode(p("separator"))) Then n = n + 1
            End If
        End If
    Next
    ByHand d, takes, done
    InsideChapters d, parts, starting, leftOver
    PageNumbersFix = n
End Function

' Sets only what differs. True when anything did.
Private Function SetNumbers(ByVal pn As Object, ByVal fmt As Long, ByVal restart As Boolean, ByVal startAt As Long, ByVal lvl As Long, ByVal sep As Long) As Boolean
    Dim did As Boolean
    If pn.NumberStyle <> fmt Then pn.NumberStyle = fmt: did = True
    If CBool(pn.RestartNumberingAtSection) <> restart Then pn.RestartNumberingAtSection = restart: did = True
    If restart Then
        If pn.StartingNumber <> startAt Then pn.StartingNumber = startAt: did = True
    End If
    If CBool(pn.IncludeChapterNumber) <> (lvl > 0) Then pn.IncludeChapterNumber = (lvl > 0): did = True
    If lvl > 0 Then
        If pn.HeadingLevelForChapter <> lvl - 1 Then pn.HeadingLevelForChapter = lvl - 1: did = True
        If pn.ChapterPageSeparator <> sep Then pn.ChapterPageSeparator = sep: did = True
    End If
    SetNumbers = did
End Function

' A section number put beside the page number by hand (a heading field, or typed) comes out of the header or footer: the
' section's own setting shows it now, so the page and the table of contents read the same (1.68.0, open item 272, XP-4; the
' app's op_page_by_hand). A header or footer shared with pages that take no section number keeps what is typed in it.
Private Sub ByHand(ByVal d As Object, ByRef takes() As Long, ByVal done As Collection)
    Dim k As Variant, i As Long, j As Long, hf As Object, owner As Object, some As Boolean, all As Boolean, idx As Long, p As Object, was As String
    For Each k In Array(wdHeaderFooterPrimary, wdHeaderFooterFirstPage, wdHeaderFooterEvenPages, -wdHeaderFooterPrimary, -wdHeaderFooterFirstPage, -wdHeaderFooterEvenPages)
        idx = Abs(k)
        i = 1
        Do While i <= UBound(takes)
            Set owner = OneOf(d.Sections(i), k, idx)
            some = False: all = True
            j = i
            Do                                       ' the sections that show this one
                If takes(j) >= 0 Then some = True
                If takes(j) <= 0 Then all = False
                j = j + 1
                If j > UBound(takes) Then Exit Do
                Set hf = OneOf(d.Sections(j), k, idx)
                If Not hf.LinkToPrevious Then Exit Do
            Loop
            If some And (idx = wdHeaderFooterPrimary Or owner.Exists) Then
                For Each p In owner.Range.Paragraphs
                    was = TakeOut(p.Range, all)
                    If Len(was) > 0 Then done.Add SKW_Row("Page numbers", "Section " & i, was, "The section number was put in the " & IIf(k > 0, "footer", "header") & " by hand. It came out, because Word numbers these pages by section now and the table of contents shows the same number.")
                Next
            End If
            i = j
        Loop
    Next
End Sub

Private Function OneOf(ByVal sec As Object, ByVal k As Long, ByVal idx As Long) As Object
    If k > 0 Then Set OneOf = sec.Footers(idx) Else Set OneOf = sec.Headers(idx)
End Function

' Takes a section number beside PAGE out of one paragraph. typed: a typed one may go too. Returns what it read, or "".
Private Function TakeOut(ByVal pr As Object, ByVal typed As Boolean) As String
    Dim g As Object, f As Object, a As Long, r As Object, m As Object, marks As String
    marks = "[\-.:;" & ChrW(8209) & ChrW(8211) & ChrW(8212) & "]"
    For Each g In pr.Fields
        If g.Type = wdFieldPage Then
            a = g.Code.Start - 1
            For Each f In pr.Fields
                If f.Type = wdFieldStyleRef And f.Result.End < a Then
                    If SKW_TeRx("^\s*STYLEREF\s+(?:\d|""?heading \d""?)(?:\s|$)", True).Test(f.Code.Text) And SKW_TeRx("\\[nrw]\b|[\\][s]\b", True).Test(f.Code.Text) Then
                        Set r = pr.Duplicate
                        r.SetRange f.Result.End + 1, a
                        If SKW_TeRx("^ ?" & marks & " ?$").Test(r.Text) Then
                            TakeOut = f.Result.Text & r.Text & g.Result.Text
                            r.SetRange f.Code.Start - 1, a
                            r.Delete
                            Exit Function
                        End If
                    End If
                End If
            Next
            If typed And a > pr.Start Then
                Set r = pr.Duplicate
                r.SetRange pr.Start, a
                For Each m In SKW_TeRx("(?:^|\s)((?:\d{1,3}|[IVXLC]{1,7}|[A-Z])" & marks & ")$").Execute(r.Text)
                    r.SetRange a - Len(m.SubMatches(0)), a
                    If r.Text = m.SubMatches(0) And r.Fields.Count = 0 And Not NamedBefore(pr, r.Start) Then
                        TakeOut = r.Text & g.Result.Text
                        r.Delete
                        Exit Function
                    End If
                Next
            End If
        End If
    Next
End Function

' "Volume II-39" numbers a volume, not a section: that number stays.
Private Function NamedBefore(ByVal pr As Object, ByVal at As Long) As Boolean
    Dim r As Object
    Set r = pr.Duplicate
    r.SetRange pr.Start, at
    NamedBefore = SKW_TeRx("\b(?:Volume|Vol\.?|Book|Part|Tab)\s+$", True).Test(r.Text)
End Function

' A chapter that does not start a section can't start its pages at 1 again: Word restarts page numbers only at a section.
Private Sub InsideChapters(ByVal d As Object, ByVal parts As Collection, ByVal starting As Object, ByVal leftOver As Collection)
    Dim x As Object, st As Object, r As Object, p As Object, sec As Object, seen As Object
    Set seen = CreateObject("Scripting.Dictionary")
    For Each x In parts
        If Len(x("format")) > 0 And Len(x("chapter_style")) > 0 Then
            If x("restart") = "each" Then
                Set st = SKW_GetStyle(d, x("chapter_style"))
                If Not st Is Nothing Then
                    For Each r In SKW_StyleRanges(d.Content, st, 500)
                        For Each p In r.Paragraphs
                            Set sec = p.Range.Sections(1)
                            If Len(Trim$(Replace(p.Range.Text, vbCr, ""))) > 0 And Not seen.Exists(p.Range.Start) Then
                                seen(p.Range.Start) = True
                                If Not starting.Exists(sec.Range.Start) Or Not FirstWords(sec, p) Then
                                    leftOver.Add SKW_Row("Page numbers", SKW_Page(p.Range), SKW_Excerpt(p.Range.Text, 80), "This chapter does not start a new section, so its page numbers do not start again")
                                End If
                            End If
                        Next
                    Next
                End If
            End If
        End If
    Next
End Sub

' Whether a paragraph is the first of its section that holds words.
Private Function FirstWords(ByVal sec As Object, ByVal p As Object) As Boolean
    Dim s As String
    If p.Range.Start <= sec.Range.Start Then FirstWords = True: Exit Function
    s = ActiveDocument.Range(sec.Range.Start, p.Range.Start).Text
    FirstWords = (Len(Trim$(Replace(Replace(s, vbCr, ""), Chr$(12), ""))) = 0)
End Function
