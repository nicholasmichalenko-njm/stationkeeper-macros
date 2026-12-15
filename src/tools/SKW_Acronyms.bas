Attribute VB_Name = "SKW_Acronyms"
' =====================================================================
' Stationkeeper Tools: acronyms (a quick check, not the Stationkeeper app).
'   AcronymQuickCheck   report: acronyms in the typed text, first use in running
'                       text, defined or not, on the team list or not
' Text only: pictures and images are not read. For a full check (pictures,
' customer lists, the master database), use the Stationkeeper app.
' =====================================================================
Option Explicit

' 1.33.1 (WF2): words around a change found this many times cannot say which one is meant; the search stops there
' (each place costs a count of the paragraphs before it, so thousands of places kept Word busy for half an hour).
Private Const FU_MAXHITS As Long = 50

' Lists every acronym in the typed text with its count, where it is first used in running text (from the first Heading 1 on; not tables, headings, captions or the table of contents), whether it is spelled out there as "Words (ACR)", and its meaning from the team list (the Acronyms sheet, or an acronym list exported from the Stationkeeper app: setting AcronymList). Text only: pictures are not read. Changes nothing.
Public Sub AcronymQuickCheck()
    SKW_Show SKW_AcronymQuickCheck()
End Sub

' Team meanings: the Acronyms sheet, then the app's export (setting AcronymList: an Excel or CSV file
' whose first row names a Term or Acronym column and a Definition or Meaning column).
Public Function SKW_AcronymList() As Object
    Dim m As Object, r As Object, p As String
    Set m = CreateObject("Scripting.Dictionary")
    m.CompareMode = 0
    For Each r In SKW_Rows("Acronyms")
        If r.Exists("acronym") Then
            If Len(r("acronym")) > 0 And Not m.Exists(r("acronym")) Then m(r("acronym")) = IIf(r.Exists("definition"), r("definition"), "")
        End If
    Next
    p = SKW_Setting("AcronymList", "")
    If Len(p) > 0 Then ReadExport p, m
    Set SKW_AcronymList = m
End Function

Private Sub ReadExport(ByVal p As String, ByVal m As Object)
    Dim xl As Object, wb As Object, v As Variant, r As Long, c As Long, ct As Long, cd As Long, h As String, t As String
    If Len(Dir$(p)) = 0 Then Exit Sub
    On Error GoTo Done
    Set xl = CreateObject("Excel.Application")
    xl.DisplayAlerts = False
    Set wb = xl.Workbooks.Open(FileName:=p, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
    v = wb.Worksheets(1).UsedRange.Value
    If IsArray(v) Then
        For c = LBound(v, 2) To UBound(v, 2)
            h = LCase$(Trim$(CStr(v(LBound(v, 1), c))))
            If ct = 0 And (h = "term" Or h = "acronym" Or h = "acronym or abbreviation" Or h = "abbreviation") Then ct = c
            If cd = 0 And (h = "definition" Or h = "selected definition" Or h = "meaning" Or h = "long form" Or h = "stands for") Then cd = c
        Next
        If ct > 0 Then
            For r = LBound(v, 1) + 1 To UBound(v, 1)
                t = Trim$(CStr(v(r, ct)))
                If Len(t) > 0 And Not m.Exists(t) Then
                    If cd > 0 Then m(t) = Trim$(CStr(v(r, cd))) Else m(t) = ""
                End If
            Next
        End If
    End If
Done:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    If Not xl Is Nothing Then xl.Quit
End Sub

Private Function IsRoman(ByVal t As String) As Boolean
    Dim i As Long
    For i = 1 To Len(t)
        If InStr("IVXLCDM", Mid$(t, i, 1)) = 0 Then Exit Function
    Next
    IsRoman = True
End Function

' 1.35.0 (app 4.194.0, FU2; his answers of 2026-12-14, "First Heading 1" and "Neither counts"): where first use is
' counted from, as the Stationkeeper app counts it. The first paragraph at outline level 1 (Heading 1) that is not in
' the table of contents and does not head it; 0 when there is none (counted from the top).
Private Function FuTextStart(ByVal d As Object) As Long
    Dim p As Object, q As Object, n As Long
    On Error GoTo none
    For Each p In d.Paragraphs
        n = n + 1
        If n Mod 500 = 0 Then SKW_Status "Acronym quick check: finding the first Heading 1..."
        If p.OutlineLevel = 1 Then
            If Not FuInToc(d, p) Then
                Set q = p.Next
                Do While Not q Is Nothing
                    If Len(Trim$(Replace(q.Range.Text, vbCr, ""))) > 0 Or FuInToc(d, q) Then Exit Do
                    Set q = q.Next
                Loop
                If q Is Nothing Then FuTextStart = p.Range.Start: Exit Function
                If Not FuInToc(d, q) Then FuTextStart = p.Range.Start: Exit Function
            End If
        End If
    Next
none:
    FuTextStart = 0
End Function

' The report's words for where the count started.
Private Function FuStartWords(ByVal d As Object, ByVal at As Long) As String
    If at <= 0 Then FuStartWords = "no Heading 1 found: counted from the start": Exit Function
    FuStartWords = "counted from """ & SKW_Excerpt(Replace(d.Range(at, at).Paragraphs(1).Range.Text, vbCr, ""), 60) & """"
End Function

' True in a table of contents or of figures, or a paragraph in a TOC style.
Private Function FuInToc(ByVal d As Object, ByVal p As Object) As Boolean
    Dim t As Object, i As Long, nm As String
    On Error Resume Next
    For Each t In d.TablesOfContents
        If p.Range.Start >= t.Range.Start And p.Range.Start < t.Range.End Then FuInToc = True: Exit Function
    Next
    For Each t In d.TablesOfFigures
        If p.Range.Start >= t.Range.Start And p.Range.Start < t.Range.End Then FuInToc = True: Exit Function
    Next
    nm = p.Style.NameLocal
    For i = -28 To -20                                   ' wdStyleTOC9 to wdStyleTOC1
        If nm = d.Styles(i).NameLocal Then FuInToc = True: Exit Function
    Next
End Function

' True for a paragraph of the running text: not the table of contents, a caption (the Caption style or Word's
' numbering, a SEQ field), a title or a subtitle. Headings and tables are told apart by the caller.
Private Function FuRunningText(ByVal d As Object, ByVal p As Object) As Boolean
    Dim fl As Object, nm As String
    On Error Resume Next
    If FuInToc(d, p) Then Exit Function
    nm = p.Style.NameLocal
    If nm = d.Styles(wdStyleCaption).NameLocal Or nm = d.Styles(wdStyleTitle).NameLocal Or nm = d.Styles(wdStyleSubtitle).NameLocal Then Exit Function
    For Each fl In p.Range.Fields
        If fl.Type = wdFieldSequence Then Exit Function
    Next
    FuRunningText = True
End Function
' True when the acronym at r is written "Words (ACR)".
Private Function DefinedHere(ByVal d As Object, ByVal r As Object) As Boolean
    Dim b As Object, a As Object
    If r.Start < 2 Then Exit Function
    Set b = d.Range(r.Start - 1, r.Start)
    Set a = d.Range(r.End, r.End + 1)
    If b.Text = "(" And (a.Text = ")" Or (a.Text = "s" And d.Range(r.End + 1, r.End + 2).Text = ")")) Then DefinedHere = True
End Function

Public Function SKW_AcronymQuickCheck() As String
    Dim d As Object, msg As String, list As Object, ign As Collection, f As Object, t As String, info As Object, k As Variant
    Dim rows As New Collection, lastStart As Long, inTable As Boolean, heading As Boolean, e As Variant, n As Long
    Dim nTerms As Long, nNotDef As Long, nUnknown As Long, firstPg As String, defFirst As String, onList As String
    Dim textStart As Long
    Set SKW_LastReport = Nothing
    msg = SKW_Begin("Acronym quick check", False)
    If Len(msg) > 0 Then SKW_AcronymQuickCheck = msg: Exit Function
    Set d = ActiveDocument
    Set list = SKW_AcronymList()
    Set ign = SKW_Column("Ignore", "Text")
    Set info = CreateObject("Scripting.Dictionary")
    textStart = FuTextStart(d)                   ' 1.35.0 (app 4.194.0, FU2): the cover and title pages never count
    ' term -> Array(count, first page (running text), defined at that first use, defined anywhere, first page anywhere)
    Set f = d.Content.Duplicate
    With f.Find
        .ClearFormatting
        .Text = "<[A-Z][A-Z0-9&]{1,9}>"
        .MatchWildcards = True
        .Format = False
        .Forward = True
        .Wrap = wdFindStop
    End With
    lastStart = -1
    Do While f.Find.Execute
        If f.Start = lastStart Then Exit Do
        lastStart = f.Start
        t = f.Text
        If t Like "*[A-Z]*[A-Z]*" And Not IsRoman(t) And Not SKW_InList(ign, t) Then
            If Not info.Exists(t) Then
                If info.Count >= 2000 Then Exit Do
                info(t) = Array(0, "", "", False, SKW_Page(f))
            End If
            e = info(t)
            e(0) = e(0) + 1
            If DefinedHere(d, f) Then e(3) = True
            If Len(e(1)) = 0 Then
                inTable = f.Information(wdWithInTable)
                heading = False
                On Error Resume Next
                heading = (f.Paragraphs(1).Format.OutlineLevel <= 9)
                On Error GoTo 0
                If Not inTable And Not heading And f.Start >= textStart Then heading = Not FuRunningText(d, f.Paragraphs(1))
                If Not inTable And Not heading And f.Start >= textStart Then
                    e(1) = SKW_Page(f)
                    e(2) = IIf(DefinedHere(d, f), "Yes", "No")
                End If
            End If
            info(t) = e
        End If
        f.Collapse wdCollapseEnd
        n = n + 1
        If n Mod 200 = 0 Then SKW_Status "Acronym quick check: " & info.Count & " term(s)..."
    Loop
    For Each k In info.Keys
        e = info(k)
        nTerms = nTerms + 1
        firstPg = e(1): defFirst = e(2)
        If Len(firstPg) = 0 Then firstPg = "only outside the running text (first seen page " & e(4) & ")": defFirst = "-"
        If list.Exists(k) Then onList = list(k) Else onList = "": nUnknown = nUnknown + 1
        If defFirst = "No" Then nNotDef = nNotDef + 1
        rows.Add SKW_Row(k, e(0), firstPg, defFirst & IIf(defFirst = "No" And e(3), " (spelled out later)", ""), _
            IIf(list.Exists(k), "Yes", "No"), onList)
    Next
    SKW_Finish
    SKW_Report "Acronym Quick Check (text only)", "Text only: pictures and images are not scanned, so acronyms inside them are not listed. " & _
        "For pictures, customer lists and the master database, use the Stationkeeper app. " & nTerms & " acronym(s); " & nNotDef & _
        " not spelled out at their first use in running text (" & FuStartWords(d, textStart) & "; tables, headings, captions, the table of contents, headers and footers do not count); " & nUnknown & " not on the team list (" & list.Count & _
        " meanings from the Acronyms sheet" & IIf(Len(SKW_Setting("AcronymList", "")) > 0, " and the app's export", "") & "). Changes nothing.", _
        Array("Acronym", "Uses", "First use in running text (page)", "Spelled out there", "On the team list", "Team meaning"), rows
    SKW_AcronymQuickCheck = nTerms & " acronym(s), " & nNotDef & " not spelled out at first use, " & nUnknown & " not on the team list (text only)."
End Function

' =====================================================================
' 1.33.0 (M-FU): Apply First-Use Fixes. The Stationkeeper app decides, this applies.
' The app's Our drafts > First use... (Stationkeeper 4.155.0) keeps each first-use finding's answer, Fix or
' Leave as it is, and writes the ones answered Fix to <effort's folder>\Stationkeeper Data\first_use_fixes.json:
'   {"format": 1, "written": "...", "volumes": {"<volume>": {"draft": "<file name>", "checked": "...",
'     "fixes": [{"term", "definition", "kind": "before" | "again" | "once", "para", "where",
'                "edits": [{"para", "context", "at", "find", "replace"}]}]}}}
' Each edit says: in paragraph para (counted from 1 in the app's reading), the words context hold find at
' character at (from 0); put replace in its place. The macro finds context in the document, checks find is
' still there, and makes the change as a tracked change. Text that changed since the check is skipped and listed.
' =====================================================================

' Applies the spelled-out-at-first-use fixes the Stationkeeper app's First use review marked Fix, as tracked changes. Go through them one at a time (Apply, Skip, Apply the rest) or apply them all. Text that changed since the app's check is skipped and listed. One Ctrl+Z undoes it all.
Public Sub ApplyFirstUseFixes()
    Dim s As String
    s = SKW_ApplyFirstUseFixes("")
    If Left$(s, 3) = "NO|" Then
        If SKW_IsQuiet() Then Exit Sub
        If MsgBox(Mid$(s, 4) & vbCr & vbCr & "Run Acronym Quick Check (text only) now?", vbYesNo + vbQuestion, SKW_APP) = vbYes Then AcronymQuickCheck
        Exit Sub
    End If
    SKW_Show s
End Sub

' The first_use_fixes.json for this document: in the Stationkeeper Data folder of the effort folder it sits in
' (it or one up to eight folders above), else in the linked effort's.
Public Function SKW_FirstUseFile(ByVal d As Object) As String
    Dim fso As Object, f As String, i As Long, info As Object
    Const NM As String = "\Stationkeeper Data\first_use_fixes.json"
    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    f = d.Path
    If Len(f) > 0 And LCase$(Left$(f, 4)) <> "http" Then
        For i = 1 To 8
            If Len(f) = 0 Then Exit For
            If fso.FileExists(f & NM) Then SKW_FirstUseFile = f & NM: Exit Function
            f = fso.GetParentFolderName(f)
        Next
    End If
    Set info = Application.Run("SK_LinkInfo")      ' 1.33.1: only with the menu module; a tools-only template skips it
    If Not info Is Nothing Then
        If Len(info("dataDir")) > 0 Then
            If fso.FileExists(info("dataDir") & "\first_use_fixes.json") Then SKW_FirstUseFile = info("dataDir") & "\first_use_fixes.json"
        End If
    End If
End Function

' A plain value from a parsed JSON object ("" when missing, null or not plain). 1.33.1 (WF2): the tools' own, as
' SK_JGet lives in the menu module and a template with the tools alone could not compile this module.
Private Function FuGet(ByVal o As Object, ByVal k As String) As String
    If o Is Nothing Then Exit Function
    If TypeName(o) <> "Dictionary" Then Exit Function
    If Not o.Exists(k) Then Exit Function
    If IsObject(o(k)) Then Exit Function
    If IsNull(o(k)) Then Exit Function
    FuGet = CStr(o(k))
End Function

Private Function FuNum(ByVal o As Object, ByVal k As String) As Long
    Dim v As String
    v = FuGet(o, k)
    If Len(v) > 0 And IsNumeric(v) Then FuNum = CLng(v)
End Function

Private Function FuList(ByVal o As Object, ByVal k As String) As Collection
    Set FuList = New Collection
    On Error Resume Next
    If o.Exists(k) Then
        If TypeName(o(k)) = "Collection" Then Set FuList = o(k)
    End If
End Function

Private Function FuKind(ByVal k As String) As String
    Select Case k
        Case "before": FuKind = "Used before it is spelled out"
        Case "again": FuKind = "Spelled out again"
        Case "once": FuKind = "Never used again"
        Case Else: FuKind = k
    End Select
End Function

Private Function FuEsc(ByVal s As String) As String
    FuEsc = Replace(s, "^", "^^")
End Function

' Where an edit's text is now: the range of find, or Nothing. why says what was found instead.
Private Function FuLocate(ByVal d As Object, ByVal e As Object, ByRef why As String) As Object
    Dim ctx As String, fnd As String, rep As String, at As Long, para As Long, hits As Collection, h As Object
    Dim r As Object, best As Object, bestGap As Long, gap As Long, inner As Collection, s0 As Long, revised As Boolean
    ctx = FuGet(e, "context"): fnd = FuGet(e, "find"): rep = FuGet(e, "replace")
    at = FuNum(e, "at"): para = FuNum(e, "para")
    why = "changed"
    On Error GoTo Done
    If Len(fnd) = 0 Then why = "nothing to find": Exit Function
    If at < 0 Or at + Len(fnd) > Len(ctx) Then ctx = fnd: at = 0
    If Len(ctx) > 250 Then          ' Word finds at most 255 characters: keep the words nearest find
        s0 = at - 60: If s0 < 0 Then s0 = 0
        If Len(fnd) + 120 <= 250 Then ctx = Mid$(ctx, s0 + 1, Len(fnd) + 120): at = at - s0 Else ctx = fnd: at = 0
        If at + Len(fnd) > Len(ctx) Then ctx = fnd: at = 0
    End If
    If Len(ctx) > 250 Then why = "too long to find": Exit Function
    Set hits = SKW_TextRanges(d.Content, FuEsc(ctx), False, True, False, FU_MAXHITS)
    bestGap = -1
    If hits.Count >= FU_MAXHITS Then why = "found too often to tell which": Exit Function   ' 1.33.1 (WF2)
    For Each h In hits
        Set r = d.Range(h.Start + at, h.Start + at + Len(fnd))
        If r.Text <> fnd Then
            Set inner = SKW_TextRanges(h, FuEsc(fnd), False, True)
            If inner.Count = 1 Then Set r = inner(1) Else Set r = Nothing
        End If
        If Not r Is Nothing Then
            If r.Revisions.Count = 0 Then
                gap = Abs(d.Range(0, r.Start).Paragraphs.Count - para)
                If bestGap < 0 Or gap < bestGap Then Set best = r: bestGap = gap
            Else
                revised = True              ' a tracked change is on it already: this run's earlier one, or someone's
            End If
        End If
    Next
    If best Is Nothing And revised Then why = "already"
    If best Is Nothing And Not revised Then
        ' Already done: the words around it now hold the replacement.
        If Len(rep) > 0 And Len(Left$(ctx, at) & rep & Mid$(ctx, at + Len(fnd) + 1)) <= 250 Then
            If SKW_TextRanges(d.Content, FuEsc(Left$(ctx, at) & rep & Mid$(ctx, at + Len(fnd) + 1)), False, True, False, 1).Count > 0 Then why = "already"
        End If
    End If
    Set FuLocate = best
    Exit Function
Done:
    Set FuLocate = Nothing
End Function

' Makes find into replace with the least change, so the tracked change shows only what is new or gone.
Private Sub FuApply(ByVal d As Object, ByVal r As Object, ByVal fnd As String, ByVal rep As String)
    Dim p As Long, a As Long, b As Long
    a = r.Start: b = r.End
    p = InStr(1, rep, fnd, vbBinaryCompare)
    If p > 0 And Len(fnd) > 0 Then                  ' "TERM" -> "Words (TERM)": add before and after
        If p + Len(fnd) <= Len(rep) Then d.Range(b, b).InsertAfter Mid$(rep, p + Len(fnd))
        If p > 1 Then d.Range(a, a).InsertBefore Left$(rep, p - 1)
        Exit Sub
    End If
    If Len(rep) > 0 Then
        If Left$(fnd, Len(rep)) = rep Then p = 1 Else p = InStrRev(fnd, rep, -1, vbBinaryCompare)
    End If
    If p > 0 Then                                   ' "Words (TERM)" -> "TERM", or -> "Words": take away the rest
        If p + Len(rep) <= Len(fnd) Then d.Range(a + p - 1 + Len(rep), b).Delete
        If p > 1 Then d.Range(a, a + p - 1).Delete
        Exit Sub
    End If
    r.Text = rep
End Sub

' mode: "" asks; "all" applies every fix; "step:1,2,3,..." answers the step-through questions in turn (tests).
' Returns the summary, or "NO|why" when there is nothing from the app to apply.
Public Function SKW_ApplyFirstUseFixes(ByVal mode As String, Optional ByVal volume As String = "") As String
    Dim d As Object, msg As String, p As String, data As Variant, vols As Object, vk As Variant, vol As Object, vname As String
    Dim fx As Object, e As Object, fixes As Collection, edits As Collection, plan As New Collection, item As Variant
    Dim r As Object, why As String, rows As New Collection, nApplied As Long, nSkipped As Long, nAlready As Long, nLeft As Long
    Dim track As Boolean, ans As String, restAll As Boolean, steps As Variant, stepAt As Long, i As Long, ok As Boolean
    Dim taken As New Collection, t As Variant, clash As Boolean, list As String, n As Long, firstOk As Boolean
    Set SKW_LastReport = Nothing
    If Documents.Count = 0 Then SKW_ApplyFirstUseFixes = "Open a document first.": Exit Function
    Set d = ActiveDocument
    p = SKW_FirstUseFile(d)
    If Len(p) = 0 Then
        SKW_ApplyFirstUseFixes = "NO|No first-use answers from the Stationkeeper app for this document's effort. In the app, open Acronyms > " & _
            "Our drafts, check the drafts, then First use... and answer Fix or Leave as it is; the fixes come here. " & _
            "(Looked in the Stationkeeper Data folder of the effort's folder this document is in, and of the linked effort.)"
        Exit Function
    End If
    On Error GoTo Unreadable
    Set data = SKW_Json(SKW_ReadUtf8(p))           ' 1.33.1 (WF2): the tools' own reader, so a tools-only template compiles
    If data Is Nothing Then GoTo Unreadable
    If FuGet(data, "format") <> "1" Then GoTo Unreadable
    Set vols = data("volumes")
    On Error GoTo 0
    ' Which volume: the one named, else the one whose draft is this file, else the only one, else ask.
    If Len(volume) > 0 Then
        If vols.Exists(volume) Then vname = volume
    Else
        For Each vk In vols.Keys
            If LCase$(FuGet(vols(vk), "draft")) = LCase$(d.Name) Then vname = vk: Exit For
        Next
        If Len(vname) = 0 And vols.Count = 1 Then vname = vols.Keys()(0)
        If Len(vname) = 0 And vols.Count > 1 And Not SKW_IsQuiet() Then
            For Each vk In vols.Keys
                n = n + 1
                list = list & n & "  " & vk & " (checked " & FuGet(vols(vk), "checked") & ", " & FuGet(vols(vk), "draft") & ")" & vbCr
            Next
            ans = InputBox("Which volume is this document?" & vbCr & vbCr & list & vbCr & "Type the number.", "Apply First-Use Fixes", "1")
            If IsNumeric(ans) Then
                If CLng(ans) >= 1 And CLng(ans) <= vols.Count Then vname = vols.Keys()(CLng(ans) - 1)
            End If
            If Len(vname) = 0 Then SKW_ApplyFirstUseFixes = "Nothing was changed.": Exit Function
        End If
    End If
    If Len(vname) = 0 Then
        SKW_ApplyFirstUseFixes = "NO|The Stationkeeper app's first-use answers name no volume for " & d.Name & ". In the app, check this draft on Our drafts and open First use..."
        Exit Function
    End If
    Set vol = vols(vname)
    Set fixes = FuList(vol, "fixes")
    If fixes.Count = 0 Then
        SKW_ApplyFirstUseFixes = "NO|No finding of " & vname & " is answered Fix in the Stationkeeper app (checked " & FuGet(vol, "checked") & ", " & _
            FuGet(vol, "draft") & "). Answer them on Our drafts > First use..., then run this again."
        Exit Function
    End If
    msg = SKW_Begin("Apply first-use fixes", True)
    If Len(msg) > 0 Then SKW_ApplyFirstUseFixes = msg: Exit Function
    ' Find every edit before changing anything: Word keeps the ranges in step as text is added or taken away.
    For Each fx In fixes
        Set edits = FuList(fx, "edits")
        firstOk = True
        i = 0
        For Each e In edits
            i = i + 1
            Set r = Nothing
            If firstOk Then Set r = FuLocate(d, e, why) Else why = "first"
            If Not r Is Nothing Then
                clash = False
                For Each t In taken
                    If r.Start < t(1) And t(0) < r.End Then clash = True
                Next
                If clash Then Set r = Nothing: why = "overlap"
            End If
            If r Is Nothing Then
                If why = "already" Then
                    nAlready = nAlready + 1
                Else
                    nSkipped = nSkipped + 1
                    rows.Add SKW_Row(FuGet(fx, "term"), FuKind(FuGet(fx, "kind")), FuGet(e, "find"), FuGet(e, "replace"), _
                        Choose(IIf(why = "first", 2, IIf(why = "overlap", 3, 1)), "Skipped: the text changed since the app's check", _
                            "Skipped: its first use was skipped, so this would leave the acronym not spelled out", "Skipped: another fix changes the same words"))
                End If
                ' The kind "before" spells out at the first edit; with that gone the rest would leave the acronym undefined.
                If i = 1 And FuGet(fx, "kind") = "before" And why <> "already" Then firstOk = False
            Else
                taken.Add Array(r.Start, r.End)
                plan.Add Array(r, FuGet(e, "find"), FuGet(e, "replace"), fx)
            End If
        Next
    Next
    track = d.TrackRevisions
    On Error GoTo Fail
    d.TrackRevisions = True
    If Left$(mode, 5) = "step:" Then steps = Split(Mid$(mode, 6), ",")
    For Each item In plan
        Set r = item(0)
        Set fx = item(3)
        ok = (mode = "all") Or restAll
        If Not ok Then
            If IsArray(steps) Then
                If stepAt <= UBound(steps) Then ans = Trim$(steps(stepAt)) Else ans = ""
                stepAt = stepAt + 1
            Else
                Application.ScreenUpdating = True
                r.Select
                ActiveWindow.ScrollIntoView r, True
                ans = InputBox(FuKind(FuGet(fx, "kind")) & ": " & FuGet(fx, "term") & IIf(Len(FuGet(fx, "definition")) > 0, " (" & FuGet(fx, "definition") & ")", "") & vbCr & vbCr & _
                    "Change """ & Left$(item(1), 120) & """" & vbCr & "to """ & Left$(item(2), 120) & """" & vbCr & vbCr & _
                    "1  Apply" & vbCr & "2  Skip" & vbCr & "3  Apply this and the rest" & vbCr & vbCr & "Type the number. Cancel stops; what was applied stays.", _
                    "Apply First-Use Fixes", "1")
                Application.ScreenUpdating = False
            End If
            Select Case ans
                Case "1": ok = True
                Case "3": ok = True: restAll = True
                Case "2"
                    nLeft = nLeft + 1
                    rows.Add SKW_Row(FuGet(fx, "term"), FuKind(FuGet(fx, "kind")), item(1), item(2), "Skipped by you")
                Case Else
                    Exit For
            End Select
        End If
        If ok Then
            FuApply d, r, item(1), item(2)
            nApplied = nApplied + 1
        End If
    Next
    n = plan.Count - nApplied - nLeft          ' not reached when stopped
    d.TrackRevisions = track
    SKW_Finish
    If rows.Count > 0 Then
        SKW_Report "Apply First-Use Fixes", "The first-use fixes the Stationkeeper app's First use review marked Fix for " & vname & _
            " (checked " & FuGet(vol, "checked") & ", " & FuGet(vol, "draft") & ") that were not applied to " & d.Name & ", and why. " & _
            "Text that changed since the check is left as it is: check the draft again in the app.", _
            Array("Acronym", "Finding", "Text", "Would become", "Why not applied"), rows
    End If
    SKW_ApplyFirstUseFixes = "Applied " & nApplied & " change(s) as tracked changes from the Stationkeeper app's first-use answers for " & vname & _
        " (checked " & FuGet(vol, "checked") & ")." & _
        IIf(nAlready > 0, vbCr & nAlready & " were already done.", "") & _
        IIf(nSkipped > 0, vbCr & nSkipped & " skipped: the text changed since the app's check, or its first use did (listed in the report, with why).", "") & _
        IIf(nLeft > 0, vbCr & nLeft & " skipped by you.", "") & _
        IIf(n > 0, vbCr & "Stopped: " & n & " not reached.", "") & _
        vbCr & "Review > Next to go through them. One Ctrl+Z undoes it all."
    Exit Function
Unreadable:
    SKW_ApplyFirstUseFixes = "NO|The first-use answers file cannot be read (" & p & "). Open First use... on Our drafts in the Stationkeeper app again to write it."
    Exit Function
Fail:
    msg = Err.Description
    On Error Resume Next
    d.TrackRevisions = track
    SKW_Finish
    SKW_ApplyFirstUseFixes = "Stopped: " & msg & ". Press Ctrl+Z to undo what was done."
End Function
