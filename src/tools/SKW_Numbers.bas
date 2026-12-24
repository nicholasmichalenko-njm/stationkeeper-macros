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

' Makes every number right: typed captions become fields, caption and page numbers follow the effort's Formatting, and lists and cross-references are refreshed. A reference whose caption or heading was moved or retyped is pointed to it again. Fields that pull in outside files are kept as they are. Lists what it put right and what it could not fix. One Ctrl+Z undoes it.
Public Sub FixNumbers()
    SKW_Show SKW_FixNumbers()
End Sub

Public Function SKW_FixNumbers() As String
    Dim msg As String, leftOver As New Collection, done As New Collection, d As Object, x As Variant
    Set SKW_LastReport = Nothing
    msg = SKW_NumbersNow(leftOver, done)
    If leftOver.Count + done.Count > 0 Then
        Set d = ActiveDocument
        For Each x In leftOver
            done.Add x
        Next
        SKW_Report "Update Field Codes", Replace(msg, vbCr, " ") & IIf(leftOver.Count = 0, "", " What was left is for you to look at."), Array("What", "Page", "Words", "What was done, or why it was left"), done
        msg = msg & vbCr & "The list is open."
    End If
    SKW_FixNumbers = msg
End Function

' The whole run on the document in front, as one Undo step. Returns what it did in words; leftOver gets
' (what, page, words, why) for each thing it could not fix; done the same for each lost reference it put right.
Public Function SKW_NumbersNow(ByVal leftOver As Collection, Optional ByVal done As Collection) As String
    Dim nRefs As Long, nKept As Long, d As Object, msg As String, track As Boolean, fixedCaps As Long, fixedPages As Long, nFields As Long, why As String, onIt As Boolean
    msg = SKW_Begin("Update field codes", True)
    If Len(msg) > 0 Then SKW_NumbersNow = msg: Exit Function
    Set d = ActiveDocument
    If d.ProtectionType <> wdNoProtection Then SKW_Finish: SKW_NumbersNow = "This document is protected. Nothing was changed.": Exit Function
    track = d.TrackRevisions
    SKW_UndoMark d
    d.TrackRevisions = False
    If done Is Nothing Then Set done = New Collection
    msg = SKW_RunNumbers(d, leftOver, done, onIt, why, fixedCaps, fixedPages, nRefs, nFields, nKept)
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
        If Not seen.Exists(x(2)) Then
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
                               ByRef fixedCaps As Long, ByRef fixedPages As Long, ByRef nRefs As Long, ByRef nFields As Long, ByRef nKept As Long) As String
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
        fixedPages = PageNumbersFix(d, leftOver)
    End If
    ' What references point to, before the refresh reads it (1.67.0, SKW_RefMemory).
    SKW_Status "Reading the cross-references..."
    nRefs = SKW_RefRepair(d, onIt, done, leftOver, reasons)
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

Private Function PageNumbersFix(ByVal d As Object, ByVal leftOver As Collection) As Long
    Dim parts As Collection, sec As Object, i As Long, k As Long, cur As Long, fs As String, starts As Boolean, chap As Boolean, restart As Boolean
    Dim p As Object, pn As Object, lvl As Long, n As Long, bad As Object, starting As Object
    Set parts = SKW_DesignRows("page_numbers")
    If parts.Count = 0 Then Exit Function
    Set bad = CreateObject("Scripting.Dictionary")
    Set starting = CreateObject("Scripting.Dictionary")
    For Each sec In d.Sections
        i = i + 1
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
            If lvl >= 0 Then
                restart = (p("restart") = "part" And starts)
                If p("restart") = "each" And chap Then restart = (sec.PageSetup.Orientation = wdOrientPortrait)
                Set pn = sec.Headers(wdHeaderFooterPrimary).PageNumbers
                If SetNumbers(pn, StyleCode(p("format")), restart, CLng(Val(p("start_at"))), lvl, SepCode(p("separator"))) Then n = n + 1
            End If
        End If
    Next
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
