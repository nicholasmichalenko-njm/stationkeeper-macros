Attribute VB_Name = "SKW_Lib"
' =====================================================================
' Stationkeeper Tools: shared plumbing for the Word tools.
' Option Private Module keeps everything here out of Word's Macros list.
' Nothing here depends on the Stationkeeper Macros menu; the tools work
' with or without it.
' =====================================================================
Option Explicit
Option Private Module

Public Const SKW_APP As String = "Stationkeeper Tools"
Public Const SKW_VERSION As String = "1.78.0"

Public SKW_StdError As String            ' why the standards workbook could not be read, last time
Public SKW_TestRoots As String           ' tests: sync folders to look in, in place of this PC's
Public SKW_Quiet As Boolean              ' tests: no message boxes, reports made hidden
Public SKW_ForceCoauthored As Boolean    ' tests: behave as if the file is co-authored
Public SKW_LastReport As Object          ' the last report document made
Public SKW_LastRows As Long              ' findings in the last report
Public SKW_FindRows As Collection         ' the last report's rows, for Go to Next Finding
Public SKW_FindCol As Long                ' which column of those rows holds the document's text
Public SKW_FindDoc As String              ' the document that report checked
Public SKW_FindTitle As String
Public SKW_FindPos As Long
Public SKW_Fixable As Long                ' what the last check found that its fix can put right
Public SKW_Collect As Collection          ' not Nothing while a set runs: reports are gathered, not opened
Public SKW_ProgressLine As String         ' what the progress window last said (kept while tests run, when no window shows)
Public SKW_TestUser As String            ' tests: the person at the PC, in place of the Windows and Word user names
Public SKW_TestTemplate As String        ' tests: the template the document in front is attached to, in place of its own
Public Const SKW_ADMIN_SHEET As String = "Stationkeeper Admins"
Public Const SKW_ADMIN_TOOLS As String = "|SKW_Capture.CaptureStyles|SKW_Capture.CaptureBannedPhrase|SKW_Capture.CaptureHeadingNumbering|"
Public SKW_ProgressForce As Boolean       ' tests: show the window at once and even when quiet

Private mUndo As Boolean
Private mMarked As Boolean               ' the open Undo step holds something (SKW_UndoMark)
Private mScreen As Boolean
Private mStd As Object
Private mStdPath As String
Private mStdStamp As Date
Private mStdRead As Boolean
Private mEffPath As String             ' the effort's standards workbook laid over the Global Standards, or ""
Private mEffStamp As Date
Private mEffNote As String             ' what the overlay did, for reports
Private mReadKind As String            ' what the workbook last read says it is on its Read me tab, or ""
Private mReadOwner As String           ' and whose it says it is
Private mReadStarts As String          ' and, for an effort's or a program's, the template set it says it starts from (1.58.0)
Private mSetPath As String             ' that set's own workbook beside the Global Standards, or "" for the first set
Private mSetStamp As Date              ' 0 while it is not there
Private mSetNote As String             ' what came of it, for reports
Private mStdKind As String
Private mStdOwner As String
Private mEffKind As String
Private mEffOwner As String
Private mEffVol As String              ' what the document said of its volume when that was done (1.78.0, D119)
Private mEffVols As Boolean            ' the effort's workbook holds rows for one volume, so another volume's document reads it again
Private mEffLaid As Boolean            ' the effort's workbook was read and is laid over the Global Standards (1.76.0)
Private mEffFound As Boolean           ' the effort's workbook in use was found by the document's folder, not pointed to
Private mFindDoc As String             ' the document the last folder search was for
Private mFindAt As Single
Private mFindPath As String
Private mFindNote As String            ' why nothing was used, when the folder holds more than one
Private mMerged As Object
Private mMergedKey As String
Private mRules As Object
Private mRulesKey As String
Private mDes As Object, mDesKey As String
Private mEff As Object
Private mEffAt As Date
Private mProgTitle As String              ' the tool running
Private mProgStart As Single              ' Timer when it began
Private mProgLast As Single               ' Timer at the last update
Private mProgPump As Single               ' Timer at the last DoEvents
Private mProgShown As Boolean
Private mProgOn As Boolean                ' a tool is running
Private mStepTotal As Long
Private mStepDone As Long
Private mStepWhat As String
Private mSetAt As Long                    ' in a set: the check running (1-based), else 0
Private mSetOf As Long

' ---------------------------------------------------------------------
' Start and finish. changes = True for tools that change the document:
' they are blocked on co-authored files and grouped into one undo step.
' ---------------------------------------------------------------------
Public Function SKW_Begin(ByVal title As String, ByVal changes As Boolean) As String
    If Documents.Count = 0 Then
        SKW_Begin = "Open a document first."
        Exit Function
    End If
    If changes And SKW_IsCoauthored(ActiveDocument) Then
        SKW_Begin = "This document is on SharePoint or OneDrive with AutoSave on. To protect your co-authors' edits, " & _
            "tools that change the document do not run on it. Turn AutoSave off for this run, or use a copy. " & _
            "Report tools still run."
        Exit Function
    End If
    mScreen = Application.ScreenUpdating
    Application.ScreenUpdating = False
    ProgBegin title
    mUndo = False
    If changes Then
        On Error Resume Next
        If Not Application.UndoRecord.IsRecordingCustomRecord Then
            Application.UndoRecord.StartCustomRecord Left$("Stationkeeper: " & title, 64)
            mUndo = (Err.Number = 0)
        End If
        Err.Clear
    End If
End Function

' 1.65.0: for a tool that puts a stopped change back with Undo. A bookmark put in and taken out again makes sure the tool's
' Undo step holds something, so SKW_PutBack never undoes the person's own last edit. Call SKW_UndoMark after SKW_Begin,
' before the first change and before the tool's own On Error; call SKW_PutBack after SKW_Finish.
Public Sub SKW_UndoMark(ByVal d As Object)
    mMarked = False
    If Not mUndo Then Exit Sub
    On Error Resume Next
    d.Bookmarks.Add "SKW_UndoMark", d.Range(0, 0)
    mMarked = (Err.Number = 0)
    d.Bookmarks("SKW_UndoMark").Delete
End Sub

Public Sub SKW_PutBack(ByVal d As Object)
    On Error Resume Next
    If mMarked Then d.Undo 1
    mMarked = False
End Sub

Public Sub SKW_Finish()
    On Error Resume Next
    If mUndo Then Application.UndoRecord.EndCustomRecord
    mUndo = False
    Application.ScreenUpdating = True
    Application.StatusBar = False
    If mSetAt = 0 Then SKW_ProgressDone
End Sub

Public Function SKW_IsCoauthored(ByVal d As Object) As Boolean
    Dim a As Boolean
    If SKW_ForceCoauthored Then SKW_IsCoauthored = True: Exit Function
    On Error Resume Next
    If LCase$(Left$(d.FullName, 8)) = "https://" Then
        a = True
        a = d.AutoSaveOn
        SKW_IsCoauthored = a
    End If
End Function

' Quiet while tests run: set here, or by the menu's tester through the registry.
Public Function SKW_IsQuiet() As Boolean
    SKW_IsQuiet = SKW_Quiet Or (GetSetting(SKW_APP, "Run", "quiet", "") = "1")
End Function

Public Sub SKW_Say(ByVal msg As String)
    SKW_ProgressDone
    If SKW_IsQuiet() Then Exit Sub
    MsgBox SKW_WithSetNote(msg), vbInformation, SKW_APP
End Sub

' Shows a tool's result: the report if one was made, else a message.
Public Sub SKW_Show(ByVal summary As String)
    SKW_ProgressDone
    If SKW_IsQuiet() Then Exit Sub
    If Not SKW_LastReport Is Nothing Then
        On Error Resume Next
        SKW_LastReport.Activate
        Application.StatusBar = Left$(Replace(summary, vbCr, " "), 250)
    Else
        MsgBox SKW_WithSetNote(summary), vbInformation, SKW_APP
    End If
End Sub

' What a tool is doing now. Text that holds "12 of 340" moves the bar; other text shows as a phase. "" ends it.
Public Sub SKW_Status(ByVal s As String)
    Static re As Object
    Dim m As Object, pct As Double, t As Single
    If Len(s) = 0 Then
        Application.StatusBar = ""
        If mSetAt = 0 Then SKW_ProgressDone
        Exit Sub
    End If
    pct = -1
    On Error Resume Next
    If re Is Nothing Then
        Set re = CreateObject("VBScript.RegExp")
        re.Pattern = "(\d+) of (\d+)"
    End If
    Set m = re.Execute(s)
    If m.Count > 0 Then
        If CDbl(m(0).SubMatches(1)) > 0 Then pct = CDbl(m(0).SubMatches(0)) / CDbl(m(0).SubMatches(1)) * 100
        t = Timer
        If t >= mProgLast And t - mProgLast < 0.3 And pct < 100 Then Exit Sub
    End If
    On Error GoTo 0
    ProgShow s, pct
End Sub

' A counted loop: say how many items there are, then call SKW_Step once for each.
Public Sub SKW_Steps(ByVal total As Long, ByVal what As String)
    mStepTotal = total
    mStepDone = 0
    mStepWhat = what
End Sub

Public Sub SKW_Step()
    Dim t As Single
    mStepDone = mStepDone + 1
    t = Timer
    If t >= mProgLast And t - mProgLast < 0.3 Then Exit Sub
    If mStepTotal > 0 Then
        ProgShow mStepWhat & " " & mStepDone & " of " & mStepTotal, mStepDone / mStepTotal * 100
    Else
        ProgShow mStepWhat & " " & mStepDone, -1
    End If
End Sub

' Names the tool that is starting and starts its clock, for tools that do not go through SKW_Begin.
Public Sub SKW_ProgressTitle(ByVal title As String)
    ProgBegin title
End Sub

' Keeps the window alive inside a long item (a table of many pages) without changing what it says.
Public Sub SKW_Pulse()
    Dim t As Single
    t = Timer
    If t >= mProgPump And t - mProgPump < 1.5 Then Exit Sub
    mProgPump = t
    On Error Resume Next
    If mProgShown Then frmSKWProgress.Repaint
    DoEvents
End Sub

Private Sub ProgBegin(ByVal title As String)
    If mSetAt > 0 Then Exit Sub          ' a set keeps its own title and clock
    On Error Resume Next
    If mProgShown Then Unload frmSKWProgress
    mProgShown = False
    On Error GoTo 0
    mProgTitle = title
    If Len(mProgTitle) > 0 Then mProgTitle = UCase$(Left$(mProgTitle, 1)) & Mid$(mProgTitle, 2)
    mProgStart = Timer
    mProgLast = 0
    mProgPump = Timer
    mProgOn = True
    mStepTotal = 0: mStepDone = 0: mStepWhat = ""
    SKW_ProgressLine = ""
End Sub

Private Function Minutes(ByVal secs As Double) As String
    If secs < 60 Then
        Minutes = "under a minute"
    ElseIf secs < 3600 Then
        Minutes = "about " & CLng(secs / 60) & " min"
    Else
        Minutes = "about " & Format$(secs / 3600, "0.0") & " h"
    End If
End Function

' Updates the status bar and the window. pct below zero: no count to go by.
Private Sub ProgShow(ByVal line As String, ByVal pct As Double)
    Dim t As Single, el As Double, tm As String, all As Double
    t = Timer
    If Not mProgOn Then
        ' A tool that never called SKW_Begin (the deck and workbook tools): start the clock here.
        mProgTitle = "Stationkeeper Tools"
        mProgStart = t: mProgPump = t: mProgOn = True
    End If
    If t < mProgStart Then mProgStart = t          ' the clock passed midnight
    mProgLast = t
    el = t - mProgStart
    all = pct
    If mSetAt > 0 And mSetOf > 0 Then
        If pct < 0 Then all = (mSetAt - 1) / mSetOf * 100 Else all = ((mSetAt - 1) + pct / 100) / mSetOf * 100
    End If
    tm = "Running " & IIf(el < 60, Format$(el, "0") & " s", CLng(Int(el / 60)) & " min " & Format$(el - 60 * Int(el / 60), "0") & " s")
    If all >= 2 And all < 100 And el >= 4 Then tm = tm & "   |   " & Minutes(el * (100 - all) / all) & " left"
    SKW_ProgressLine = mProgTitle & " | " & line & IIf(all >= 0, " | " & Format$(all, "0") & "%", "")
    On Error Resume Next
    Application.StatusBar = Left$(mProgTitle & ": " & line & IIf(all >= 0, "  (" & Format$(all, "0") & "%)", ""), 250)
    If SKW_IsQuiet() And Not SKW_ProgressForce Then Exit Sub
    ' Quick tools end before the window is worth showing.
    If Not mProgShown Then
        If el < 0.7 And Not SKW_ProgressForce Then Exit Sub
        frmSKWProgress.Show 0
        mProgShown = True
    End If
    frmSKWProgress.SetState mProgTitle, line, all, tm & IIf(all >= 0, "   |   " & Format$(all, "0") & "%", "")
    ' Word marks itself Not Responding unless it gets a turn now and then.
    If t - mProgPump > 1.5 Or t < mProgPump Then
        mProgPump = t
        DoEvents
    End If
End Sub

' ---------------------------------------------------------------------
' Where reports are kept. With no folder chosen a report opens unsaved, as before.
' The Stationkeeper Macros menu and admin set the same folder.
' ---------------------------------------------------------------------
Public Function SKW_ReportsFolder() As String
    Dim d As String
    d = GetSetting(SKW_APP, "Reports", "folder", "")
    If Len(d) > 0 Then
        On Error Resume Next
        If Len(Dir$(d, vbDirectory)) = 0 Then d = ""
        If Err.Number <> 0 Then d = ""
    End If
    SKW_ReportsFolder = d
End Function

Public Sub SKW_SetReportsFolder(ByVal d As String)
    On Error Resume Next
    If Len(d) > 0 Then
        If Len(Dir$(d, vbDirectory)) = 0 Then MkDir d
        SaveSetting SKW_APP, "Reports", "folder", d
    Else
        DeleteSetting SKW_APP, "Reports", "folder"
    End If
End Sub

' Saves a new report in the reports folder as "<report> - <what was checked> - <date time>.docx",
' or marks it as nothing to save when no folder is chosen.
Public Sub SKW_KeepReport(ByVal d As Object, ByVal title As String, ByVal srcName As String)
    Dim f As String, nm As String, v As Variant, p As String, n As Long
    If d Is Nothing Then Exit Sub
    f = SKW_ReportsFolder()
    On Error Resume Next
    If Len(f) > 0 Then
        nm = title & " - " & SKW_Stem(srcName) & " - " & Format$(Now, "yyyy-mm-dd hhnn")
        For Each v In Array("\", "/", ":", "*", "?", """", "<", ">", "|")
            nm = Replace(nm, CStr(v), " ")
        Next
        p = f & "\" & nm & ".docx"
        Do While Len(Dir$(p)) > 0
            n = n + 1
            p = f & "\" & nm & " (" & (n + 1) & ").docx"
        Loop
        Err.Clear
        d.SaveAs2 FileName:=p, FileFormat:=12, AddToRecentFiles:=False
        If Err.Number <> 0 Then SKW_Status "The report could not be saved in " & f & ". It is open and not saved."
    End If
    d.Saved = True
End Sub

' Ends the progress window. Safe to call when none shows.
Public Sub SKW_ProgressDone()
    On Error Resume Next
    If mProgShown Then Unload frmSKWProgress
    mProgShown = False
    mProgOn = False
    mSetAt = 0: mSetOf = 0
    mStepTotal = 0: mStepDone = 0
End Sub

' Tests: what the window shows now, or "(no window)".
Public Function SKW_ProgressProbe() As String
    If mProgShown Then SKW_ProgressProbe = frmSKWProgress.Probe() Else SKW_ProgressProbe = "(no window)"
End Function

' ---------------------------------------------------------------------
' Stories: every part of the document (body, headers, footers, notes,
' text boxes), following the linked headers and footers too.
' ---------------------------------------------------------------------
Public Function SKW_Stories(ByVal d As Object) As Collection
    Dim c As New Collection, r As Object
    On Error Resume Next
    For Each r In d.StoryRanges
        Do While Not r Is Nothing
            c.Add r
            Set r = r.NextStoryRange
        Loop
    Next
    Set SKW_Stories = c
End Function

Public Function SKW_StoryName(ByVal t As Long) As String
    Select Case t
        Case wdMainTextStory: SKW_StoryName = "Body"
        Case wdFootnotesStory: SKW_StoryName = "Footnotes"
        Case wdEndnotesStory: SKW_StoryName = "Endnotes"
        Case wdCommentsStory: SKW_StoryName = "Comments"
        Case wdTextFrameStory: SKW_StoryName = "Text box"
        Case wdEvenPagesHeaderStory, wdPrimaryHeaderStory, wdFirstPageHeaderStory: SKW_StoryName = "Header"
        Case wdEvenPagesFooterStory, wdPrimaryFooterStory, wdFirstPageFooterStory: SKW_StoryName = "Footer"
        Case Else: SKW_StoryName = "Other"
    End Select
End Function

Public Function SKW_Page(ByVal r As Object) As String
    On Error Resume Next
    If r.StoryType = wdMainTextStory Or r.StoryType = wdFootnotesStory Or r.StoryType = wdEndnotesStory Then
        SKW_Page = CStr(r.Information(wdActiveEndAdjustedPageNumber))
    Else
        SKW_Page = "Section " & r.Information(wdActiveEndSectionNumber)
    End If
End Function

' A file name or path without its extension ("Deck.pptx" -> "Deck"; "Deck" stays "Deck").
Public Function SKW_Stem(ByVal nm As String) As String
    Dim i As Long
    i = InStrRev(nm, ".")
    If i > 1 And i > InStrRev(nm, "\") + 1 Then SKW_Stem = Left$(nm, i - 1) Else SKW_Stem = nm
End Function

' The extension with its dot (".pptx"), or "".
Public Function SKW_Ext(ByVal nm As String) As String
    SKW_Ext = Mid$(nm, Len(SKW_Stem(nm)) + 1)
End Function

Public Function SKW_Excerpt(ByVal s As String, Optional ByVal n As Long = 90) As String
    Dim i As Long, ch As String, out As String
    s = Replace(Replace(Replace(Replace(s, vbCr, " "), vbLf, " "), vbTab, " "), Chr$(7), " ")
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If AscW(ch) >= 32 Or AscW(ch) < 0 Then out = out & ch
        If Len(out) >= n Then out = out & "...": Exit For
    Next
    SKW_Excerpt = Trim$(out)
End Function

' ---------------------------------------------------------------------
' Reports: a new Word document with the findings in one table.
' rows holds Variant arrays, one value per column.
' ---------------------------------------------------------------------
Public Function SKW_Report(ByVal title As String, ByVal intro As String, ByVal cols As Variant, _
                           ByVal rows As Collection) As Object
    Set SKW_Report = SKW_ReportFor(title, intro, cols, rows, "")
End Function

' sourceName: what was checked when it is not the active Word document (a deck, a workbook).
Public Function SKW_ReportFor(ByVal title As String, ByVal intro As String, ByVal cols As Variant, _
                              ByVal rows As Collection, ByVal sourceName As String) As Object
    ' Written as an HTML file and opened as a new document, so nothing is edited in Word while it is
    ' made: the checked document's Undo list cannot pick up a step (Word sometimes files edits made to
    ' a hidden new document under the active one).
    Dim src As Object, d As Object, h As String, r As Variant, i As Long, tmp As String, v As Variant
    Dim parts() As String, one As String, n As Long, srcName As String
    If Not SKW_Collect Is Nothing Then
        ' A set is running: keep this report as one part of the set's report.
        SKW_Collect.Add Array(title, intro, cols, rows)
        SKW_LastRows = rows.Count
        Exit Function
    End If
    If Len(sourceName) = 0 Then
        Set src = ActiveDocument
        srcName = src.Name
    Else
        srcName = sourceName
    End If
    h = "<html><head><meta charset=""utf-8""><style>body{font-family:Calibri,sans-serif;font-size:10pt}" & _
        "h1{font-size:16pt}table{border-collapse:collapse}th,td{border:1px solid #999;padding:2pt 4pt;vertical-align:top;font-size:9pt}" & _
        "th{background:#DDEBF7;text-align:left}</style></head><body>" & _
        "<h1>" & SKW_Html(title) & "</h1><p>" & IIf(Len(sourceName) > 0, "File: ", "Document: ") & SKW_Html(srcName) & " &nbsp; " & Format$(Now, "yyyy-mm-dd hh:nn") & _
        " &nbsp; " & SKW_Html(SKW_StdNote()) & IIf(Len(SKW_StdChanged()) > 0, " &nbsp; (" & SKW_Html(SKW_StdChanged()) & ")", "") & "</p>"
    ' 1.51.0 (RF1): every run names the effort's rules set for the effort, before its results
    one = SKW_EffortSetRules()
    If Len(one) > 0 Then h = h & "<p><b>" & SKW_Html(one) & "</b></p>"
    h = h & "<p>" & SKW_Html(intro) & "</p>"
    If rows.Count > 0 Then
        h = h & "<table><thead><tr>"
        For Each v In cols
            h = h & "<th>" & SKW_Html(CStr(v)) & "</th>"
        Next
        h = h & "</tr></thead><tbody>"
        ReDim parts(1 To rows.Count)
        n = 0
        For Each r In rows
            n = n + 1
            one = "<tr>"
            For i = LBound(r) To UBound(r)
                one = one & "<td>" & SKW_Html(SKW_Excerpt(CStr(r(i)), 400)) & "</td>"
            Next
            parts(n) = one & "</tr>"
        Next
        h = h & Join(parts, "") & "</tbody></table>"
    Else
        h = h & "<p><b>No findings.</b></p>"
    End If
    h = h & "</body></html>"
    tmp = Environ$("TEMP") & "\Stationkeeper report " & Format$(Now, "hhnnss") & Int(Rnd() * 10000) & ".htm"
    SKW_WriteUtf8 tmp, h
    On Error Resume Next
    Set d = Documents.Add(Template:=tmp, Visible:=Not SKW_IsQuiet())
    If d Is Nothing Then
        Err.Clear
        Set d = Documents.Open(FileName:=tmp, AddToRecentFiles:=False, Visible:=Not SKW_IsQuiet())
    End If
    Kill tmp
    On Error GoTo 0
    SKW_KeepReport d, title, srcName
    SKW_LastRows = rows.Count
    ' Remember the findings so Go to Next Finding can walk through them in the document.
    SKW_FindCol = -1
    i = 0
    For Each v In cols
        Select Case LCase$(CStr(v))
            Case "text", "excerpt", "text before", "first use", "sentence", "first cell"
                If SKW_FindCol < 0 Then SKW_FindCol = i
        End Select
        i = i + 1
    Next
    Set SKW_FindRows = rows
    If src Is Nothing Then SKW_FindDoc = "" Else SKW_FindDoc = src.FullName
    SKW_FindTitle = title
    SKW_FindPos = 0
    Set SKW_LastReport = d
    Set SKW_ReportFor = d
    If SKW_IsQuiet() And Not src Is Nothing Then src.Activate
End Function

' ---------------------------------------------------------------------
' A set: several checks in one run and one report (1.7.0). checks holds
' "Function name|Label" (and "|argument" for a check that takes one).
' Labels listed in the DeliveryCheckSkip setting are left out.
' ---------------------------------------------------------------------
Public Function SKW_RunSet(ByVal title As String, ByVal sourceName As String, ByVal checks As Variant, ByVal skippable As Boolean) As String
    Dim c As Variant, a As Variant, res As String, h As String, sumRows As String, body As String, part As Variant, r As Variant, v As Variant
    Dim i As Long, nRun As Long, nFind As Long, nWith As Long, skip As String, tmp As String, d As Object, src As Object, before As Long, one As String
    Dim labels As New Collection, nPart As Long
    If Len(sourceName) = 0 Then
        If Documents.Count = 0 Then SKW_RunSet = "Open a document first.": Exit Function
        Set src = ActiveDocument
        sourceName = src.Name
    End If
    If skippable Then skip = ";" & LCase$(Replace(SKW_Setting("DeliveryCheckSkip", ""), "; ", ";")) & ";"
    Set SKW_Collect = New Collection
    SKW_ProgressDone
    ProgBegin title
    mSetOf = UBound(checks) - LBound(checks) + 1
    For Each c In checks
        a = Split(CStr(c), "|")
        mSetAt = mSetAt + 1
        If InStr(1, skip, ";" & LCase$(a(1)) & ";", vbTextCompare) = 0 Or Len(skip) < 3 Then
            mProgTitle = title & ": " & a(1) & " (" & mSetAt & " of " & mSetOf & ")"
            ProgShow "Starting", -1
            before = SKW_Collect.Count
            res = ""
            On Error Resume Next
            If UBound(a) >= 2 Then res = Application.Run(CStr(a(0)), CStr(a(2))) Else res = Application.Run(CStr(a(0)))
            If Err.Number <> 0 Then res = "Could not run: " & Err.Description
            Err.Clear
            On Error GoTo 0
            If Not src Is Nothing Then src.Activate
            nRun = nRun + 1
            i = 0
            If SKW_Collect.Count > before Then
                i = SKW_Collect(SKW_Collect.Count)(3).Count
                labels.Add CStr(a(1))
            End If
            nFind = nFind + i
            If i > 0 Then nWith = nWith + 1
            sumRows = sumRows & "<tr><td>" & SKW_Html(CStr(a(1))) & "</td><td>" & SKW_Html(Split(res & vbCr, vbCr)(0)) & "</td><td>" & IIf(SKW_Collect.Count > before, CStr(i), "") & "</td></tr>"
        Else
            sumRows = sumRows & "<tr><td>" & SKW_Html(CStr(a(1))) & "</td><td>Left out (DeliveryCheckSkip)</td><td></td></tr>"
        End If
    Next
    SKW_Finish
    For Each part In SKW_Collect
        nPart = nPart + 1
        body = body & "<h2>" & SKW_Html(CStr(labels(nPart))) & "</h2><p>" & SKW_Html(CStr(part(1))) & "</p>"
        If part(3).Count > 0 Then
            body = body & "<table><thead><tr>"
            For Each v In part(2)
                body = body & "<th>" & SKW_Html(CStr(v)) & "</th>"
            Next
            body = body & "</tr></thead><tbody>"
            For Each r In part(3)
                one = "<tr>"
                For i = LBound(r) To UBound(r)
                    one = one & "<td>" & SKW_Html(SKW_Excerpt(CStr(r(i)), 400)) & "</td>"
                Next
                body = body & one & "</tr>"
            Next
            body = body & "</tbody></table>"
        Else
            body = body & "<p><b>No findings.</b></p>"
        End If
    Next
    Set SKW_Collect = Nothing
    h = "<html><head><meta charset=""utf-8""><style>body{font-family:Calibri,sans-serif;font-size:10pt}" & _
        "h1{font-size:16pt}h2{font-size:12pt;margin-top:14pt}table{border-collapse:collapse}th,td{border:1px solid #999;padding:2pt 4pt;vertical-align:top;font-size:9pt}" & _
        "th{background:#DDEBF7;text-align:left}</style></head><body>" & _
        "<h1>" & SKW_Html(title) & "</h1><p>File: " & SKW_Html(sourceName) & " &nbsp; " & Format$(Now, "yyyy-mm-dd hh:nn") & " &nbsp; " & SKW_Html(SKW_StdNote()) & "</p>" & _
        "<p>" & nRun & " check(s) run, " & nWith & " with findings, " & nFind & " finding(s) in all. Each check's part follows. Changes nothing.</p>" & _
        "<table><thead><tr><th>Check</th><th>Result</th><th>Findings</th></tr></thead><tbody>" & sumRows & "</tbody></table>" & body & "</body></html>"
    tmp = Environ$("TEMP") & "\Stationkeeper report " & Format$(Now, "hhnnss") & Int(Rnd() * 10000) & ".htm"
    SKW_WriteUtf8 tmp, h
    On Error Resume Next
    Set d = Documents.Add(Template:=tmp, Visible:=Not SKW_IsQuiet())
    If d Is Nothing Then
        Err.Clear
        Set d = Documents.Open(FileName:=tmp, AddToRecentFiles:=False, Visible:=Not SKW_IsQuiet())
    End If
    Kill tmp
    On Error GoTo 0
    SKW_KeepReport d, title, sourceName
    SKW_LastRows = nFind
    Set SKW_FindRows = New Collection
    SKW_FindCol = -1
    SKW_FindDoc = ""
    SKW_FindTitle = title
    Set SKW_LastReport = d
    If SKW_IsQuiet() And Not src Is Nothing Then src.Activate
    mSetAt = 0
    SKW_Status ""
    SKW_RunSet = nRun & " check(s) run, " & nWith & " with findings, " & nFind & " finding(s) in all."
End Function

' After a check: shows its result and, when it found something its fix can put right, offers the fix.
' True when the person says yes. offer says what the fix does, in one sentence.
Public Function SKW_OfferFix(ByVal summary As String, ByVal offer As String) As Boolean
    If SKW_IsQuiet() Then Exit Function
    If SKW_Fixable <= 0 Or SKW_LastReport Is Nothing Then
        SKW_Show summary
        Exit Function
    End If
    On Error Resume Next
    SKW_LastReport.Activate
    On Error GoTo 0
    SKW_OfferFix = (MsgBox(Split(summary & vbCr, vbCr)(0) & vbCr & vbCr & offer & vbCr & vbCr & _
        "Fix a copy now? The report stays open.", vbYesNo + vbQuestion, SKW_APP) = vbYes)
End Function

Public Function SKW_Html(ByVal s As String) As String
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    s = Replace(s, """", "&quot;")
    SKW_Html = Replace(Replace(s, vbCrLf, "<br>"), vbCr, "<br>")
End Function

Public Sub SKW_WriteUtf8(ByVal path As String, ByVal text As String)
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText text
    st.SaveToFile path, 2
    st.Close
End Sub

Public Function SKW_Row(ParamArray v() As Variant) As Variant
    SKW_Row = v
End Function

' ---------------------------------------------------------------------
' The rules: the linked Stationkeeper effort first, then the standards
' workbook (one per template, chosen per person), then built-in defaults.
' The workbook is read once and kept until the file changes.
' ---------------------------------------------------------------------
' ---------------------------------------------------------------------
' A file kept in OneDrive or SharePoint: Word's file picker hands back its web address
' (https://...), which the tools cannot read as a file. This finds the same file in the
' synced folder on this PC. It asks nothing of the network: it reads where this PC's
' sync folders are (the registry and the OneDrive environment variables) and looks there.
' ---------------------------------------------------------------------
Private Function SKW_FileThere(ByVal p As String) As Boolean
    On Error Resume Next
    If Len(p) = 0 Then Exit Function
    SKW_FileThere = (Len(Dir$(p)) > 0)
End Function

Private Function SKW_UrlText(ByVal s As String) As String
    Dim i As Long, res As String, h As String
    i = 1
    Do While i <= Len(s)
        If Mid$(s, i, 1) = "%" And i + 2 <= Len(s) Then
            h = Mid$(s, i + 1, 2)
            If h Like "[0-9A-Fa-f][0-9A-Fa-f]" Then
                res = res & Chr$(CLng("&H" & h))
                i = i + 3
            Else
                res = res & "%"
                i = i + 1
            End If
        Else
            res = res & Mid$(s, i, 1)
            i = i + 1
        End If
    Loop
    SKW_UrlText = res
End Function

' The folders this PC syncs: mount points of its OneDrive and SharePoint libraries.
Private Function SKW_SyncRoots() As Collection
    Const HKCU As Long = &H80000001
    Const KEY As String = "Software\SyncEngines\Providers\OneDrive"
    Dim c As New Collection, reg As Object, subs As Variant, k As Variant, mp As Variant, v As Variant
    Set SKW_SyncRoots = c
    If Len(SKW_TestRoots) > 0 Then
        For Each v In Split(SKW_TestRoots, ";")
            If Len(Trim$(v)) > 0 Then c.Add Trim$(v)
        Next
        Exit Function
    End If
    On Error Resume Next
    Set reg = GetObject("winmgmts:{impersonationLevel=impersonate}!\\.\root\default:StdRegProv")
    If Not reg Is Nothing Then
        reg.EnumKey HKCU, KEY, subs
        If IsArray(subs) Then
            For Each k In subs
                mp = ""
                reg.GetStringValue HKCU, KEY & "\" & k, "MountPoint", mp
                If Len(mp & "") > 0 Then c.Add CStr(mp)
            Next
        End If
    End If
    For Each v In Array("OneDriveCommercial", "OneDrive", "OneDriveConsumer")
        If Len(Environ$(CStr(v))) > 0 Then c.Add Environ$(CStr(v))
    Next
End Function

' How many synced folders this PC knows of (the work PC proofs report the count, never the folders).
Public Function SKW_SyncRootCount() As Long
    SKW_SyncRootCount = SKW_SyncRoots().Count
End Function

' Is this file or folder inside one of this PC's synced folders?
Public Function SKW_InSyncRoot(ByVal p As String) As Boolean
    Dim root As Variant, r As String
    For Each root In SKW_SyncRoots()
        r = CStr(root)
        If Right$(r, 1) = "\" Then r = Left$(r, Len(r) - 1)
        If Len(r) > 0 And LCase$(Left$(p, Len(r) + 1)) = LCase$(r) & "\" Then SKW_InSyncRoot = True: Exit Function
        If Len(r) > 0 And LCase$(p) = LCase$(r) Then SKW_InSyncRoot = True: Exit Function
    Next
End Function

Public Function SKW_LocalPath(ByVal p As String) As String
    Dim parts As Variant, root As Variant, n As Long, i As Long, tail As String, cand As String, first As Long
    SKW_LocalPath = p
    If LCase$(Left$(p, 4)) <> "http" Then Exit Function
    parts = Split(SKW_UrlText(Split(Split(p, "?")(0), "#")(0)), "/")
    ' parts: "https:", "", host, then the path. The synced folder holds some tail of that path.
    first = 3
    If UBound(parts) < first Then Exit Function
    For Each root In SKW_SyncRoots()
        For n = first To UBound(parts)
            tail = ""
            For i = n To UBound(parts)
                tail = tail & "\" & parts(i)
            Next
            cand = CStr(root)
            If Right$(cand, 1) = "\" Then cand = Left$(cand, Len(cand) - 1)
            cand = cand & tail
            If SKW_FileThere(cand) Then SKW_LocalPath = cand: Exit Function
        Next
    Next
End Function

Public Function SKW_StandardsPath() As String
    SKW_StandardsPath = GetSetting(SKW_APP, "Standards", ThisDocument.Name, "")
End Function

Public Sub SKW_SetStandardsPath(ByVal p As String)
    SaveSetting SKW_APP, "Standards", ThisDocument.Name, p
    Set mStd = Nothing
    mStdRead = False
End Sub

' The effort's own standards workbook (the app's "<effort> Effort Formatting.xlsx"): it holds only what the
' effort sets. Where it sets a value the value wins; a blank cell falls back to the Global Standards.
Public Function SKW_EffortStdPath() As String
    SKW_EffortStdPath = GetSetting(SKW_APP, "EffortStandards", ThisDocument.Name, "")
End Function

Public Sub SKW_SetEffortStdPath(ByVal p As String)
    If Len(p) = 0 Then
        On Error Resume Next
        DeleteSetting SKW_APP, "EffortStandards", ThisDocument.Name
        On Error GoTo 0
    Else
        SaveSetting SKW_APP, "EffortStandards", ThisDocument.Name, p
    End If
    SKW_FindReset
    Set mStd = Nothing
    mStdRead = False
End Sub

' ---------------------------------------------------------------------
' Found by its folder (1.23.0; his answer of 2026-11-18 20:01, rule 2 of UX decision 135). With no effort's
' workbook pointed to, the tools look in the folder of the document in front, then in up to three folders
' above it, for a workbook that says Effort Standards or Program Standards on its Read me tab (or carries
' the older name Effort Formatting). Pointing always wins. Two in one folder: none is used, and reports say so.
' ---------------------------------------------------------------------
' Forget the last search, so the next one looks again at once (a search is otherwise kept for five seconds).
Public Sub SKW_FindReset()
    mFindDoc = ""
    mFindPath = ""
    mFindNote = ""
End Sub

' The effort's or program's workbook in use: the one pointed to, else the one found by the document's folder.
Public Function SKW_EffortStdInUse() As String
    mEffFound = False
    SKW_EffortStdInUse = SKW_EffortStdPath()
    If Len(SKW_EffortStdInUse) > 0 Then mFindNote = "": Exit Function
    SKW_EffortStdInUse = SKW_FindEffortStd(False)
    mEffFound = (Len(SKW_EffortStdInUse) > 0)
End Function

' A folder the search may look in: not a drive, not a share's top, not the person's own profile folder or above it.
Private Function SKW_Searchable(ByVal folder As String) As Boolean
    Dim prof As String, parts As Long
    If Len(folder) <= 3 Then Exit Function
    If Left$(folder, 2) = "\\" Then
        parts = UBound(Split(Mid$(folder, 3), "\")) + 1
        If parts <= 2 Then Exit Function
    End If
    prof = Environ$("USERPROFILE")
    If Len(prof) > 0 Then
        If StrComp(folder, prof, vbTextCompare) = 0 Then Exit Function
        If StrComp(Left$(prof, Len(folder) + 1), folder & "\", vbTextCompare) = 0 Then Exit Function
    End If
    SKW_Searchable = True
End Function

' What each workbook in a list says it is, read in one visit to Excel. Returns path -> "kind|owner".
' A workbook is opened read-only, with its macros and links off; one that needs a password is passed over.
Private Function SKW_ReadKinds(ByVal paths As Collection) As Object
    Dim xl As Object, wb As Object, ws As Object, p As Variant, kind As String, owner As String, res As Object
    Set res = CreateObject("Scripting.Dictionary")
    Set SKW_ReadKinds = res
    On Error Resume Next
    Set xl = CreateObject("Excel.Application")
    If xl Is Nothing Then Exit Function
    xl.Visible = False
    xl.DisplayAlerts = False
    xl.AutomationSecurity = 3
    xl.EnableEvents = False
    xl.AskToUpdateLinks = False
    For Each p In paths
        kind = ""
        owner = ""
        Set wb = Nothing
        Set wb = xl.Workbooks.Open(FileName:=CStr(p), UpdateLinks:=0, ReadOnly:=True, Password:="-", AddToMru:=False)
        If Not wb Is Nothing Then
            Set ws = Nothing
            Set ws = wb.Worksheets("Read me")
            If Not ws Is Nothing Then SKW_ReadMeLines ws.Range("A1:C40").Value, kind, owner
            wb.Close False
        End If
        res(CStr(p)) = kind & "|" & owner
        Err.Clear
    Next
    xl.Quit
End Function

' The workbooks in one folder that are an effort's or a program's standards. What a workbook says is kept on
' this PC by its file date and size, so Excel is opened only for a workbook that is new or changed.
' cacheOnly: never open Excel; unknown comes back True when a workbook's answer was not on hand.
Private Function SKW_FolderEffortBooks(ByVal folder As String, ByVal cacheOnly As Boolean, ByRef unknown As Boolean) As Collection
    Dim f As String, names As Collection, p As Variant, sig As String, kept As String, kinds As Object, toOpen As Collection, got As Object
    Dim kind As String, hits As Collection, glob As String, n As Long, was As Boolean
    Set hits = New Collection
    Set SKW_FolderEffortBooks = hits
    Set names = New Collection
    glob = LCase$(SKW_StandardsPath())
    On Error Resume Next
    f = Dir$(folder & "\*.xlsx")
    Do While Len(f) > 0
        If Left$(f, 2) <> "~$" And LCase$(folder & "\" & f) <> glob And names.Count < 60 Then names.Add folder & "\" & f
        f = Dir$
    Loop
    Set kinds = CreateObject("Scripting.Dictionary")
    Set toOpen = New Collection
    For Each p In names
        sig = Format$(FileDateTime(CStr(p)), "yyyymmddhhnnss") & "/" & FileLen(CStr(p))
        kept = GetSetting(SKW_APP, "BookKind", LCase$(CStr(p)), "")
        If Left$(kept, Len(sig) + 1) = sig & "|" Then
            kinds(CStr(p)) = Mid$(kept, Len(sig) + 2)
        ElseIf cacheOnly Then
            unknown = True
        ElseIf FileLen(CStr(p)) > 30000000 Or toOpen.Count >= 12 Then
            ' Too large, or too many new workbooks in one folder: go by the file's name alone.
            kinds(CStr(p)) = "|"
        Else
            toOpen.Add CStr(p)
        End If
    Next
    If toOpen.Count > 0 Then
        was = mProgOn
        SKW_Status "Looking for the effort's standards beside the document..."
        Set got = SKW_ReadKinds(toOpen)
        For Each p In toOpen
            If got.Exists(CStr(p)) Then
                kinds(CStr(p)) = got(CStr(p))
                sig = Format$(FileDateTime(CStr(p)), "yyyymmddhhnnss") & "/" & FileLen(CStr(p))
                SaveSetting SKW_APP, "BookKind", LCase$(CStr(p)), sig & "|" & got(CStr(p))
            End If
        Next
        If Not was Then SKW_Status ""
        Application.StatusBar = False
    End If
    For Each p In names
        If kinds.Exists(CStr(p)) Then
            kind = Split(kinds(CStr(p)) & "|", "|")(0)
            ' No line on a Read me tab: the older name still says what it is.
            If Len(kind) = 0 Then kind = SKW_KindFromName(CStr(p))
            If kind = "Effort Standards" Or kind = "Program Standards" Then hits.Add CStr(p)
        End If
    Next
End Function

' The effort's or program's workbook for the document in front, by its folder, or "".
Public Function SKW_FindEffortStd(ByVal cacheOnly As Boolean) As String
    Dim d As Object, key As String, folder As String, lvl As Long, hits As Collection, unknown As Boolean, found As String, note As String
    On Error Resume Next
    If Documents.Count = 0 Then
        mFindDoc = ""
        mFindPath = ""
        mFindNote = ""
        Exit Function
    End If
    Set d = ActiveDocument
    key = d.FullName
    folder = d.Path
    On Error GoTo 0
    If key = mFindDoc And Abs(Timer - mFindAt) < 5 Then SKW_FindEffortStd = mFindPath: Exit Function
    If Len(folder) > 0 And LCase$(Left$(folder, 4)) = "http" Then
        ' Kept in OneDrive or SharePoint: use the folder of its copy on this PC.
        folder = SKW_LocalPath(key)
        If LCase$(Left$(folder, 4)) = "http" Then folder = "" Else folder = Left$(folder, InStrRev(folder, "\") - 1)
    End If
    If Len(folder) > 0 Then
        For lvl = 0 To 3
            If Not SKW_Searchable(folder) Then Exit For
            Set hits = SKW_FolderEffortBooks(folder, cacheOnly, unknown)
            If unknown Then Exit For
            If hits.Count = 1 Then found = hits(1): Exit For
            If hits.Count > 1 Then
                note = hits.Count & " workbooks in " & folder & " are an effort's or a program's standards, so none is used: keep one there, or point to one"
                Exit For
            End If
            If InStrRev(folder, "\") <= 3 Then Exit For
            folder = Left$(folder, InStrRev(folder, "\") - 1)
        Next
    End If
    If cacheOnly And unknown Then Exit Function    ' not known without opening Excel: nothing is remembered
    mFindDoc = key
    mFindAt = Timer
    mFindPath = found
    mFindNote = note
    SKW_FindEffortStd = found
End Function

' For the menu's line, without opening Excel: "effort|file name" or "program|file name" when a workbook is
' known to be found by the folder of the document in front, else "".
Public Function SKW_EffortFoundLine() As String
    Dim p As String, kept As String, kind As String
    If Len(SKW_EffortStdPath()) > 0 Then Exit Function
    p = SKW_FindEffortStd(True)
    If Len(p) = 0 Then Exit Function
    On Error Resume Next
    kept = GetSetting(SKW_APP, "BookKind", LCase$(p), "")
    kind = Split(kept & "||", "|")(1)
    If Len(kind) = 0 Then kind = SKW_KindFromName(p)
    SKW_EffortFoundLine = IIf(kind = "Program Standards", "program", "effort") & "|" & Mid$(p, InStrRev(p, "\") + 1)
End Function

' What the effort's workbook changed, in words: "" when none is chosen.
Public Function SKW_EffortStdNote() As String
    If Not (SKW_Workbook() Is Nothing) Then SKW_EffortStdNote = mEffNote
End Function

' ---------------------------------------------------------------------
' What a workbook says it is (1.22.0). Its Read me tab carries two visible lines, "This workbook is" and
' "It belongs to" (UX decisions 134, 135, 149). Nothing is hidden and there is no id. The label may be followed
' by the value in the same cell, or the value may sit in the next cell to the right.
' ---------------------------------------------------------------------
' v: the top left cells of the Read me tab. kind comes back as Global Standards, Effort Standards,
' Program Standards, or "" when the line is not there or says something else.
' starts (1.58.0): the template set an effort's or a program's workbook says it starts from, or "".
Public Sub SKW_ReadMeLines(ByVal v As Variant, ByRef kind As String, ByRef owner As String, Optional ByRef starts As String)
    Dim r As Long, c As Long, c2 As Long, t As String, rest As String, k As Variant, n As Long
    kind = ""
    owner = ""
    starts = ""
    If Not IsArray(v) Then Exit Sub
    For r = LBound(v, 1) To UBound(v, 1)
        For c = LBound(v, 2) To UBound(v, 2)
            t = Trim$(SKW_Cell(v(r, c)))
            n = 0
            If LCase$(Left$(t, 16)) = "this workbook is" Then
                n = 16
            ElseIf LCase$(Left$(t, 13)) = "it belongs to" Then
                n = 13
            ElseIf LCase$(Left$(t, 14)) = "it starts from" Then
                n = 14
            End If
            If n > 0 Then
                rest = Trim$(Mid$(t, n + 1))
                If Left$(rest, 1) = ":" Then rest = Trim$(Mid$(rest, 2))
                If Len(rest) = 0 Then
                    For c2 = c + 1 To UBound(v, 2)
                        If Len(rest) = 0 Then rest = Trim$(SKW_Cell(v(r, c2)))
                    Next
                End If
                If n = 14 Then
                    If Len(starts) = 0 Then starts = rest
                ElseIf n = 16 Then
                    If Len(kind) = 0 Then
                        For Each k In Array("Global Standards", "Effort Standards", "Program Standards")
                            If InStr(1, rest, CStr(k), vbTextCompare) > 0 Then kind = CStr(k)
                        Next
                    End If
                ElseIf Len(owner) = 0 Then
                    owner = rest
                End If
            End If
        Next
    Next
End Sub

' What a workbook's file name says it is, for a workbook made before the Read me lines: the app's
' "Global Standards.xlsx", "<name> Effort Formatting.xlsx", and the names of decision 133.
Public Function SKW_KindFromName(ByVal p As String) As String
    Dim nm As String
    nm = Replace(LCase$(Mid$(p, InStrRev(p, "\") + 1)), "_", " ")   ' 1.34.0 (B30): Kestrel_Effort_Standards.xlsx reads as Kestrel Effort Standards.xlsx
    If InStr(nm, "effort standards") > 0 Or InStr(nm, "effort formatting") > 0 Then
        SKW_KindFromName = "Effort Standards"
    ElseIf InStr(nm, "program standards") > 0 Then
        SKW_KindFromName = "Program Standards"
    ElseIf InStr(nm, "global standards") > 0 Then
        SKW_KindFromName = "Global Standards"
    End If
End Function

' What the chosen Global Standards workbook says it is, and the effort's or program's workbook laid over it.
Public Function SKW_StdKind() As String
    If Not (SKW_Workbook() Is Nothing) Then SKW_StdKind = mStdKind
End Function

Public Function SKW_EffKind() As String
    If Not (SKW_Workbook() Is Nothing) Then SKW_EffKind = mEffKind
End Function

Public Function SKW_EffOwner() As String
    If Not (SKW_Workbook() Is Nothing) Then SKW_EffOwner = mEffOwner
End Function

Public Function SKW_HasStandards() As Boolean
    SKW_HasStandards = Not (SKW_Std() Is Nothing)
End Function

' Where the rules came from, for the top of every report.
Public Function SKW_StdNote() As String
    Dim e As Object, wb As String
    Set e = SKW_Effort()
    If Not (SKW_Workbook() Is Nothing) Then wb = Mid$(mStdPath, InStrRev(mStdPath, "\") + 1)
    If Len(wb) > 0 And Len(mEffNote) > 0 Then wb = wb & ", with the " & IIf(mEffKind = "Program Standards", "program's ", "effort's ") & Mid$(mEffPath, InStrRev(mEffPath, "\") + 1) & " over it (" & mEffNote & _
        IIf(mEffFound, "; found by the document's folder", "") & ")"
    If Len(wb) > 0 And Len(mEffPath) = 0 And Len(mFindNote) > 0 Then wb = wb & " (" & mFindNote & ")"
    If e("ok") Then
        SKW_StdNote = "Rules: effort " & e("effort") & " rev " & e("revision") & _
            IIf(e("fromCache"), " (last complete copy: " & LCase$(e("state")) & ")", "") & _
            IIf(Len(wb) > 0, ", then " & wb, "")
    ElseIf Len(wb) > 0 Then
        SKW_StdNote = "Standards: " & wb & IIf(e("state") <> "Not linked", " (the effort's folder: " & LCase$(e("state")) & ")", "")
    Else
        SKW_StdNote = "Standards: built-in defaults (no standards workbook chosen)" & _
            IIf(e("state") <> "Not linked", " (the effort's folder: " & LCase$(e("state")) & ")", "")
    End If
End Function

' The rules the tools use: the linked effort's rules first, then the standards workbook for
' anything the effort does not set, then (in each tool) the built-in defaults.
Public Function SKW_Std() As Object
    Dim wbk As Object, e As Object, key As String
    Set wbk = SKW_Workbook()
    Set e = SKW_Effort()
    If Not e("ok") Then Set SKW_Std = wbk: Exit Function
    key = StdStamps() & "|" & IIf(wbk Is Nothing, "none", "wb") & "|" & e("key")
    If key = mMergedKey And Not mMerged Is Nothing Then Set SKW_Std = mMerged: Exit Function
    Set mMerged = SKW_Merge(wbk, e)
    mMergedKey = key
    Set SKW_Std = mMerged
End Function

' The standards workbook (read again whenever the file changes), or Nothing. When an effort's standards
' workbook is chosen too, its values are laid over the Global Standards' rows.
Public Function SKW_Workbook() As Object
    Dim p As String, stamp As Date, ep As String, estamp As Date, eff As Object, keepErr As String, starts As String
    p = SKW_StandardsPath()
    If Len(p) = 0 Then Set SKW_Workbook = Nothing: Exit Function
    On Error Resume Next
    stamp = FileDateTime(p)
    If Err.Number <> 0 Then Set SKW_Workbook = Nothing: Exit Function
    ep = SKW_EffortStdInUse()
    If Len(ep) > 0 Then
        Err.Clear
        estamp = FileDateTime(ep)
        If Err.Number <> 0 Then estamp = 0
        Err.Clear
    End If
    On Error GoTo 0
    If mStdRead And p = mStdPath And stamp = mStdStamp And ep = mEffPath And estamp = mEffStamp Then
        If mSetStamp = SKW_FileStamp(mSetPath) And (Not mEffVols Or mEffVol = DocVolume()) Then Set SKW_Workbook = mStd: Exit Function
    End If
    Set mStd = SKW_ReadWorkbook(p)
    mStdKind = mReadKind
    mStdOwner = mReadOwner
    mEffKind = ""
    mEffOwner = ""
    mStdPath = p
    mStdStamp = stamp
    mEffPath = ep
    mEffStamp = estamp
    mEffNote = ""
    mEffLaid = False
    mEffVols = False
    mEffVol = DocVolume()
    mSetPath = ""
    mSetStamp = 0
    mSetNote = ""
    mStdRead = True
    If Not mStd Is Nothing And Len(ep) > 0 Then
        If estamp = 0 Then
            mEffNote = "the effort's workbook was not found, so the Global Standards stand alone"
        Else
            keepErr = SKW_StdError
            Set eff = SKW_ReadWorkbook(ep)
            mEffKind = mReadKind
            mEffOwner = mReadOwner
            starts = mReadStarts
            If Not eff Is Nothing Then SKW_LaySet mStd, p, starts
            If eff Is Nothing Then
                mEffNote = "the effort's workbook could not be read, so the Global Standards stand alone"
            Else
                mEffNote = SKW_Overlay(mStd, eff)
                mEffLaid = True
                If mEffKind = "Program Standards" Then mEffNote = Replace(mEffNote, "by the effort", "by the program")
                If Len(mSetNote) > 0 Then mEffNote = mSetNote & "; " & mEffNote
            End If
            SKW_StdError = keepErr
        End If
    End If
    Set SKW_Workbook = mStd
End Function

' A file's date, or 0 when there is no such file (or no name).
Private Function SKW_FileStamp(ByVal p As String) As Date
    If Len(p) = 0 Then Exit Function
    On Error Resume Next
    SKW_FileStamp = FileDateTime(p)
    If Err.Number <> 0 Then SKW_FileStamp = 0
    Err.Clear
End Function

' Everything the rules in use were read from, by name and date: a new value means a tool reads its own copy again (1.58.0).
Public Function SKW_StdKey() As String
    If SKW_Workbook() Is Nothing Then SKW_StdKey = "none": Exit Function
    SKW_StdKey = StdStamps()
End Function

Private Function StdStamps() As String
    StdStamps = mStdPath & "|" & CDbl(mStdStamp) & "|" & mSetPath & "|" & CDbl(mSetStamp) & "|" & mEffPath & "|" & CDbl(mEffStamp) & IIf(mEffVols, "|" & mEffVol, "")
End Function

' 1.58.0 (M-TS, app 4.332.0): there are several Global template sets. The first is the Global Standards workbook itself;
' another has a workbook of its own beside it, "<set's name> Template Set.xlsx", with the standards tabs only. An effort's
' workbook names its set on its Read me tab ("It starts from"). Each tab of that set's workbook that has rows takes the
' place of the Global one; a list, or any tab it does not have, stays Global. The effort's own rows go over it after.
Private Sub SKW_LaySet(ByVal glob As Object, ByVal globPath As String, ByVal setName As String)
    Dim book As Object, k As Variant, nm As String
    nm = Trim$(setName)
    If Len(nm) = 0 Or LCase$(nm) = "global standards" Then Exit Sub
    mSetPath = Left$(globPath, InStrRev(globPath, "\")) & nm & " Template Set.xlsx"
    mSetStamp = SKW_FileStamp(mSetPath)
    If mSetStamp = 0 And LCase$(nm) = "efforts" Then mSetPath = "": Exit Sub
    If mSetStamp = 0 Then
        mSetNote = "its template set " & nm & " has no workbook beside the Global Standards, so the Global Standards are used in its place"
        Exit Sub
    End If
    Set book = SKW_ReadWorkbook(mSetPath)
    If book Is Nothing Then
        mSetNote = "the workbook of its template set " & nm & " could not be read, so the Global Standards are used in its place"
        Exit Sub
    End If
    For Each k In book.Keys
        If k <> "read me" And k <> "about" And k <> "columns" And k <> "fields" Then
            If book(k).Count > 0 Then Set glob(k) = book(k)
        End If
    Next
    mSetNote = "from the template set " & nm
End Sub

' Lays an effort's workbook over the Global Standards, sheet by sheet. A row is matched by its Name (Setting on
' the Settings sheet, Label and Part on Captions; since 1.24.0 Phrase, Word, Heading, Text or From on the lists
' whose rows have no Name, Name with Used for on Fonts allowed, and since 1.32.0 Name with Set on Styles). A cell the effort fills wins; a blank cell keeps the Global
' value; a row only the effort has is added. Rows set for one volume go over those, in a document that says it is
' that volume (1.78.0, D119: see VolumeOfRows); in any other they are not used. Since 1.76.0 (D70) a row the effort marks Retired takes the Global row out, as the app's own set
' does; a Retired row with no Global row is left out. Returns what happened, in words.
Private Function SKW_Overlay(ByVal glob As Object, ByVal eff As Object) As String
    Dim nCells As Long, nRows As Long, nOut As Long, nVol As Long, nAll As Long, which As String
    nAll = VolumeRows(eff, "")
    mEffVols = (nAll > 0)
    If mEffVols Then which = VolumeOfRows(eff)
    LayRows glob, eff, "", nCells, nRows, nOut
    If Len(which) > 0 Then
        nVol = VolumeRows(eff, which)
        LayRows glob, eff, which, nCells, nRows, nOut
    End If
    SKW_Overlay = nCells & " value(s) changed and " & nRows & " row(s) added by the effort" & _
        IIf(nVol > 0, "; " & nVol & " row(s) set for " & which & " alone were used", "") & _
        IIf(nAll > nVol, "; " & (nAll - nVol) & " row(s) set for one volume were not used" & IIf(nVol = 0, "", " (they are for another)"), "") & _
        IIf(nOut > 0, "; " & nOut & " row(s) taken out by the effort", "")
End Function

' How many rows are set for this volume alone, or (which "") for any one volume.
Private Function VolumeRows(ByVal eff As Object, ByVal which As String) As Long
    Dim k As Variant, e As Object, v As String
    For Each k In eff.Keys
        If k <> "about" And k <> "columns" And k <> "read me" Then
            For Each e In eff(k)
                v = ""
                If e.Exists("volume") Then v = Trim$(e("volume"))
                If Len(v) > 0 And (Len(which) = 0 Or StrComp(v, which, vbTextCompare) = 0) Then VolumeRows = VolumeRows + 1
            Next
        End If
    Next
End Function

' The volume kind, as the workbook's Volume column has it, that the active document is, or "". The app's Response Setup
' keeps it in the document (StationkeeperSetupKind, app 4.383.0). An older one keeps only its volume's name
' (StationkeeperSetupPart): the one kind whose words stand in that name. Two that do are a guess, so none is used.
Private Function VolumeOfRows(ByVal eff As Object) As String
    Dim kind As String, nm As String, k As Variant, e As Object, v As String
    kind = DocSays("StationkeeperSetupKind")
    nm = VolWords(DocSays("StationkeeperSetupPart"))
    If Len(kind) > 0 Then VolumeOfRows = kind: Exit Function
    If Len(Trim$(nm)) = 0 Then Exit Function
    For Each k In eff.Keys
        If k <> "about" And k <> "columns" And k <> "read me" Then
            For Each e In eff(k)
                v = ""
                If e.Exists("volume") Then v = Trim$(e("volume"))
                If Len(Trim$(VolWords(v))) > 0 Then
                    If InStr(nm, VolWords(v)) > 0 And StrComp(v, VolumeOfRows, vbTextCompare) <> 0 Then
                        If Len(VolumeOfRows) > 0 Then VolumeOfRows = "": Exit Function
                        VolumeOfRows = v
                    End If
                End If
            Next
        End If
    Next
End Function

' A name's words in small letters, one space between and around them.
Private Function VolWords(ByVal s As String) As String
    Dim i As Long, c As String
    VolWords = " "
    For i = 1 To Len(s)
        c = LCase$(Mid$(s, i, 1))
        If UCase$(c) <> c Or (c >= "0" And c <= "9") Then
            VolWords = VolWords & c
        ElseIf Right$(VolWords, 1) <> " " Then
            VolWords = VolWords & " "
        End If
    Next
    If Right$(VolWords, 1) <> " " Then VolWords = VolWords & " "
End Function

' A property the app wrote in the active document, or "".
Private Function DocSays(ByVal nm As String) As String
    On Error Resume Next
    DocSays = Trim$(CStr(ActiveDocument.CustomDocumentProperties(nm).Value))
    If Err.Number <> 0 Then DocSays = ""
    Err.Clear
End Function

Private Function DocVolume() As String
    DocVolume = DocSays("StationkeeperSetupKind") & "|" & DocSays("StationkeeperSetupPart")
End Function

' One pass of the overlay: the rows for every volume (which ""), or those for that one.
Private Sub LayRows(ByVal glob As Object, ByVal eff As Object, ByVal which As String, ByRef nCells As Long, ByRef nRows As Long, ByRef nOut As Long)
    Dim k As Variant, rows As Collection, out As Collection, r As Object, e As Object, d As Object, f As Variant, idx As Object
    Dim key As String, used As Object, v As String
    For Each k In eff.Keys
        If k <> "about" And k <> "columns" And k <> "read me" Then
            Set idx = CreateObject("Scripting.Dictionary")
            For Each e In eff(k)
                v = ""
                If e.Exists("volume") Then v = Trim$(e("volume"))
                If StrComp(v, which, vbTextCompare) = 0 Then
                    key = SKW_RowKey(e, CStr(k))
                    If Len(key) > 0 Then Set idx(key) = e
                End If
            Next
            If idx.Count > 0 Then
                Set out = New Collection
                Set used = CreateObject("Scripting.Dictionary")
                Set rows = New Collection
                If glob.Exists(k) Then Set rows = glob(k)
                For Each r In rows
                    key = SKW_RowKey(r, CStr(k))
                    If RowRetired(idx, key) Then
                        nOut = nOut + 1
                        used(key) = True
                    ElseIf Len(key) > 0 And idx.Exists(key) Then
                        Set e = idx(key)
                        Set d = CreateObject("Scripting.Dictionary")
                        For Each f In r.Keys
                            d(f) = r(f)
                        Next
                        For Each f In e.Keys
                            If f <> "id" And f <> "changed" And f <> "volume" Then
                                If Len(Trim$(e(f))) > 0 Then
                                    If Not d.Exists(f) Then
                                        d("*own") = d("*own") & "|" & LCase$(CStr(f)) & "|"      ' 1.60.0: which cells are the effort's own
                                        d(f) = e(f): nCells = nCells + 1
                                    ElseIf CStr(d(f)) <> CStr(e(f)) Then
                                        ' 1.29.0 (G15): an effort's type that names another look for a kind keeps the
                                        ' Global type's look under it, as the app's deep merge does.
                                        d("*own") = d("*own") & "|" & LCase$(CStr(f)) & "|"
                                        If LCase$(CStr(k)) = "table types" And Right$(LCase$(CStr(f)), 5) = " look" And Len(Trim$(CStr(d(f)))) > 0 Then
                                            ' 1.76.0 (D70): the kind's own word names the kind's own look, so the Global type's goes.
                                            If LCase$(Trim$(CStr(e(f)))) <> OwnLook(CStr(f)) Then d("under " & f) = d(f)
                                        End If
                                        d(f) = e(f): nCells = nCells + 1
                                    End If
                                End If
                            End If
                        Next
                        d("from") = "effort"
                        out.Add d
                        used(key) = True
                    Else
                        out.Add r
                    End If
                Next
                For Each f In idx.Keys
                    If Not used.Exists(f) And Not RowRetired(idx, CStr(f)) Then
                        Set d = idx(f)
                        d("from") = "effort"
                        out.Add d
                        nRows = nRows + 1
                    End If
                Next
                Set glob(k) = out
            End If
        End If
    Next
End Sub

' Whether the effort's row under this key is marked Retired.
Private Function RowRetired(ByVal idx As Object, ByVal key As String) As Boolean
    If Len(key) = 0 Then Exit Function
    If Not idx.Exists(key) Then Exit Function
    If idx(key).Exists("status") Then RowRetired = (LCase$(Trim$(idx(key)("status"))) = "retired")
End Function

' The name of a kind of row's own look, from a Table types column: "header look" gives header.
Private Function OwnLook(ByVal col As String) As String
    col = LCase$(Trim$(col))
    Select Case col
        Case "second header look": OwnLook = "header2"
        Case "notes look": OwnLook = "note"
        Case Else: OwnLook = Left$(col, Len(col) - 5)
    End Select
End Function

' The column that tells a row apart on a tab whose rows have no Name (1.24.0), or "".
Public Function SKW_KeyColumn(ByVal tabName As String) As String
    Select Case LCase$(Trim$(tabName))
        Case "phrases", "suggestion rules": SKW_KeyColumn = "phrase"
        Case "compliance words": SKW_KeyColumn = "word"
        Case "page limits": SKW_KeyColumn = "heading"
        Case "placeholders", "ignore": SKW_KeyColumn = "text"
        Case "style map": SKW_KeyColumn = "from"
    End Select
End Function

Private Function SKW_RowKey(ByVal r As Object, Optional ByVal tabName As String = "") As String
    Dim col As String
    On Error Resume Next
    col = SKW_KeyColumn(tabName)
    If Len(col) > 0 Then
        If r.Exists(col) Then SKW_RowKey = LCase$(Trim$(r(col)))
        Exit Function
    End If
    If r.Exists("name") Then SKW_RowKey = LCase$(Trim$(r("name")))
    ' Fonts allowed: a row is told apart by Name and Used for together (agreed 2026-11-19).
    If LCase$(Trim$(tabName)) = "fonts allowed" And Len(SKW_RowKey) > 0 Then
        If r.Exists("used for") Then SKW_RowKey = SKW_RowKey & "|" & LCase$(Trim$(r("used for")))
        Exit Function
    End If
    ' 1.32.0: Styles, by Name and Set together (his answer to U2, 2026-12-03); a blank Set is in every style set.
    If LCase$(Trim$(tabName)) = "styles" And Len(SKW_RowKey) > 0 Then
        If r.Exists("set") Then SKW_RowKey = SKW_RowKey & "|" & LCase$(Trim$(r("set")))
        Exit Function
    End If
    If Len(SKW_RowKey) = 0 And r.Exists("setting") Then SKW_RowKey = LCase$(Trim$(r("setting")))
    If Len(SKW_RowKey) = 0 And r.Exists("label") Then
        SKW_RowKey = LCase$(Trim$(r("label")))
        If r.Exists("part") Then SKW_RowKey = SKW_RowKey & "|" & LCase$(Trim$(r("part")))
    End If
End Function

' Workbook sheets with the effort's sections laid over them. A section the effort sets replaces the
' sheet (even when its list is empty); settings are laid over one by one; the effort's template and
' dictionary become StyleSource and the Dictionaries sheet.
Private Function SKW_Merge(ByVal wbk As Object, ByVal e As Object) As Object
    Dim res As Object, k As Variant, rules As Object, sheet As String, rows As Collection, item As Variant
    Dim d As Object, f As Variant, setRows As Collection, r As Object, sk As Variant, done As Object, st As Object
    Set res = CreateObject("Scripting.Dictionary")
    If Not wbk Is Nothing Then
        For Each k In wbk.Keys
            Set res(k) = wbk(k)
        Next
    End If
    Set rules = e("rules")
    For Each k In rules.Keys
        If k <> "settings" And IsObject(rules(k)) Then
            If TypeName(rules(k)) = "Collection" Then
                sheet = Replace(LCase$(k), "_", " ")
                Set rows = New Collection
                For Each item In rules(k)
                    If IsObject(item) Then
                        Set d = CreateObject("Scripting.Dictionary")
                        For Each f In item.Keys
                            If Not IsObject(item(f)) Then d(Replace(LCase$(f), "_", " ")) = SKW_JText(item(f))
                        Next
                        rows.Add d
                    End If
                Next
                Set res(sheet) = rows
            End If
        End If
    Next
    ' Settings, one by one.
    Set setRows = New Collection
    Set done = CreateObject("Scripting.Dictionary")
    If rules.Exists("settings") Then
        If TypeName(rules("settings")) = "Dictionary" Then
            Set st = rules("settings")
            For Each sk In st.Keys
                If Not IsObject(st(sk)) Then
                    If Not IsNull(st(sk)) Then done(LCase$(sk)) = SKW_JText(st(sk))
                End If
            Next
        End If
    End If
    If Len(e("template")) > 0 Then done("stylesource") = e("template")
    If res.Exists("settings") Then
        For Each r In res("settings")
            If done.Exists(LCase$(r("setting"))) Then
                Set d = CreateObject("Scripting.Dictionary")
                d("setting") = r("setting"): d("value") = done(LCase$(r("setting"))): d("from") = "effort"
                setRows.Add d
                done.Remove LCase$(r("setting"))
            Else
                setRows.Add r
            End If
        Next
    End If
    For Each sk In done.Keys
        Set d = CreateObject("Scripting.Dictionary")
        d("setting") = sk: d("value") = done(sk): d("from") = "effort"
        setRows.Add d
    Next
    Set res("settings") = setRows
    If Len(e("dictionary")) > 0 Then
        Set rows = New Collection
        Set d = CreateObject("Scripting.Dictionary")
        d("path") = e("dictionary"): d("notes") = "Effort dictionary from Stationkeeper"
        rows.Add d
        Set res("dictionaries") = rows
    End If
    Set SKW_Merge = res
End Function

Private Function SKW_JText(ByVal v As Variant) As String
    If IsNull(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbBoolean Then SKW_JText = IIf(v, "Yes", "No") Else SKW_JText = CStr(v)
End Function

' ---------------------------------------------------------------------
' The linked effort's data (written by the Stationkeeper app; read only).
' The link is one folder per person per PC (set in the menu). Each run
' reads the manifest. A complete new revision is copied to a local cache
' (this person's profile, one effort, removed on Unlink); while the folder
' is mid-save, mid-sync or out of reach, the last complete copy is used.
' ---------------------------------------------------------------------
Public Function SKW_LinkFolder() As String
    SKW_LinkFolder = GetSetting(SKW_APP, "Link", "folder", "")
End Function

Public Function SKW_CacheDir() As String
    SKW_CacheDir = Environ$("LOCALAPPDATA") & "\Stationkeeper Tools\Effort cache"
End Function

Private Function SKW_DataDir(ByVal f As String) As String
    If Right$(f, 1) = "\" Then f = Left$(f, Len(f) - 1)
    If LCase$(Mid$(f, InStrRev(f, "\") + 1)) = "stationkeeper data" Then SKW_DataDir = f Else SKW_DataDir = f & "\Stationkeeper Data"
End Function

' Keys: ok, state, effort, revision, fromCache, rules (parsed rules.json), template, dictionary, key.
' Read fresh on each run; inside one run (3 seconds) the answer is reused.
Public Function SKW_Effort() As Object
    If Not mEff Is Nothing Then
        If (Now - mEffAt) * 86400# < 3 And (Now - mEffAt) >= 0 Then Set SKW_Effort = mEff: Exit Function
    End If
    Set mEff = SKW_ReadEffort()
    mEffAt = Now
    Set SKW_Effort = mEff
End Function

' Forget the last answer (after a new link, and in tests).
Public Sub SKW_ForgetEffort()
    Set mEff = Nothing
End Sub

' True when the linked effort sets this sheet (its list wins, even when empty).
Public Function SKW_FromEffort(ByVal sheet As String) As Boolean
    Dim e As Object
    Set e = SKW_Effort()
    If e("ok") Then SKW_FromEffort = e("rules").Exists(Replace(LCase$(sheet), " ", "_"))
End Function

Private Function SKW_ReadEffort() As Object
    Dim d As Object, f As String, dd As String, fso As Object, man As Object, why As String, cache As String
    Set d = CreateObject("Scripting.Dictionary")
    d("ok") = False: d("state") = "Not linked": d("effort") = "": d("revision") = "": d("fromCache") = False
    d("template") = "": d("dictionary") = "": d("key") = "": d("dataDir") = ""
    Set d("rules") = Nothing
    Set d("designs") = Nothing
    Set SKW_ReadEffort = d
    f = SKW_LinkFolder()
    If Len(f) = 0 Then Exit Function
    Set fso = CreateObject("Scripting.FileSystemObject")
    cache = SKW_CacheDir()
    dd = SKW_DataDir(f)
    d("dataDir") = dd
    If Not fso.FolderExists(f) Then
        d("state") = "Folder missing"
    ElseIf Not fso.FileExists(dd & "\manifest.json") Then
        d("state") = "No data yet"
    Else
        Set man = SKW_CheckData(dd, fso, why)
        If man Is Nothing Then
            d("state") = why
        Else
            d("state") = "Current"
            If SKW_CachedRevision(dd, fso) <> SKW_J(man, "revision") Then
                If Not SKW_CopyToCache(dd, man, fso) Then d("state") = "Incomplete"
            End If
        End If
    End If
    ' Load from the cache (it now holds this revision, or the last complete one).
    If SKW_CacheSource(fso) <> LCase$(dd) Then Exit Function
    If d("state") = "Current" Or d("state") = "Incomplete" Or d("state") = "Unreadable" Or d("state") = "Folder missing" Then
        If d("state") <> "Current" Then d("fromCache") = True
        SKW_LoadCache d, fso
    End If
End Function

' Returns the manifest when every part is there at full size and rules.json carries the same revision; else why.
Private Function SKW_CheckData(ByVal dd As String, ByVal fso As Object, ByRef why As String) As Object
    Dim man As Object, p As Variant, fp As String, rules As Object
    On Error GoTo Bad
    Set man = SKW_JParse(SKW_ReadText(dd & "\manifest.json"))
    If SKW_J(man, "contract") <> "stationkeeper.effort-data" Then GoTo Bad
    If Val(SKW_J(man, "min_reader_version")) > 1 Then why = "Needs a newer kit": Exit Function
    For Each p In man("parts")
        fp = dd & "\" & Replace(SKW_J(p, "path"), "/", "\")
        If Not fso.FileExists(fp) Then why = "Incomplete": Exit Function
        If Len(SKW_J(p, "bytes")) > 0 Then
            If CStr(FileLen(fp)) <> SKW_J(p, "bytes") Then why = "Incomplete": Exit Function
        End If
        If LCase$(SKW_J(p, "key")) = "rules" Then
            Set rules = SKW_JParse(SKW_ReadText(fp))
            If SKW_J(rules, "manifest_revision") <> SKW_J(man, "revision") Then why = "Incomplete": Exit Function
        End If
    Next
    Set SKW_CheckData = man
    Exit Function
Bad:
    why = "Unreadable"
End Function

' The cache: source.txt (which Stationkeeper Data folder), current.txt (which revision folder),
' and one folder per revision (r15\manifest.json, r15\rules\rules.json, ...). A new revision goes into
' its own folder, so a dictionary or template Word still holds open is never overwritten.
Private Function SKW_CacheSource(ByVal fso As Object) As String
    On Error Resume Next
    If fso.FileExists(SKW_CacheDir() & "\source.txt") Then SKW_CacheSource = LCase$(SKW_Line(SKW_ReadText(SKW_CacheDir() & "\source.txt")))
End Function

Private Function SKW_Line(ByVal s As String) As String
    SKW_Line = Trim$(Replace(Replace(s, vbCr, ""), vbLf, ""))
End Function

' The folder of the revision in use, or "".
Public Function SKW_CacheRoot() As String
    Dim fso As Object, cur As String
    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(SKW_CacheDir() & "\current.txt") Then Exit Function
    cur = SKW_Line(SKW_ReadText(SKW_CacheDir() & "\current.txt"))
    If Len(cur) > 0 And fso.FileExists(SKW_CacheDir() & "\" & cur & "\manifest.json") Then SKW_CacheRoot = SKW_CacheDir() & "\" & cur
End Function

Private Function SKW_CachedRevision(ByVal dd As String, ByVal fso As Object) As String
    On Error Resume Next
    If SKW_CacheSource(fso) <> LCase$(dd) Then Exit Function
    If Len(SKW_CacheRoot()) = 0 Then Exit Function
    SKW_CachedRevision = SKW_J(SKW_JParse(SKW_ReadText(SKW_CacheRoot() & "\manifest.json")), "revision")
End Function

' Copies each part into a new revision folder, checks the copies (size, revision), writes the manifest
' there, then points current.txt at it. Older revision folders are removed when nothing holds them.
Private Function SKW_CopyToCache(ByVal dd As String, ByVal man As Object, ByVal fso As Object) As Boolean
    Dim c As String, rv As String, p As Variant, rel As String, dst As String, sub1 As Object
    On Error GoTo Fail
    c = SKW_CacheDir()
    SKW_MakeDirs c, fso
    If SKW_CacheSource(fso) <> LCase$(dd) Then
        On Error Resume Next
        If fso.FileExists(c & "\current.txt") Then fso.DeleteFile c & "\current.txt", True
        On Error GoTo Fail
        SKW_WriteUtf8 c & "\source.txt", dd
    End If
    rv = "r" & SKW_J(man, "revision")
    If fso.FolderExists(c & "\" & rv) Then fso.DeleteFolder c & "\" & rv, True
    For Each p In man("parts")
        rel = Replace(SKW_J(p, "path"), "/", "\")
        dst = c & "\" & rv & "\" & rel
        SKW_MakeDirs Left$(dst, InStrRev(dst, "\") - 1), fso
        fso.CopyFile dd & "\" & rel, dst, True
        If Len(SKW_J(p, "bytes")) > 0 Then
            If CStr(FileLen(dst)) <> SKW_J(p, "bytes") Then GoTo Fail
        End If
        If LCase$(SKW_J(p, "key")) = "rules" Then
            If SKW_J(SKW_JParse(SKW_ReadText(dst)), "manifest_revision") <> SKW_J(man, "revision") Then GoTo Fail
        End If
    Next
    fso.CopyFile dd & "\manifest.json", c & "\" & rv & "\manifest.json", True
    SKW_WriteUtf8 c & "\current.txt", rv
    On Error Resume Next
    For Each sub1 In fso.GetFolder(c).SubFolders
        If LCase$(sub1.Name) <> LCase$(rv) Then sub1.Delete True
    Next
    SKW_CopyToCache = True
    Exit Function
Fail:
    SKW_CopyToCache = False
End Function

Private Sub SKW_MakeDirs(ByVal p As String, ByVal fso As Object)
    If fso.FolderExists(p) Then Exit Sub
    SKW_MakeDirs fso.GetParentFolderName(p), fso
    fso.CreateFolder p
End Sub

Private Sub SKW_LoadCache(ByVal d As Object, ByVal fso As Object)
    Dim c As String, man As Object, p As Variant, k As String, fp As String, eff As Variant
    On Error GoTo Fail
    c = SKW_CacheRoot()
    If Len(c) = 0 Then Exit Sub
    Set man = SKW_JParse(SKW_ReadText(c & "\manifest.json"))
    d("revision") = SKW_J(man, "revision")
    If man.Exists("effort") Then
        If IsObject(man("effort")) Then d("effort") = SKW_J(man("effort"), "name")
    End If
    If Len(d("effort")) = 0 Then d("effort") = "(unnamed)"
    For Each p In man("parts")
        k = LCase$(SKW_J(p, "key"))
        fp = c & "\" & Replace(SKW_J(p, "path"), "/", "\")
        If fso.FileExists(fp) Then
            Select Case k
                Case "rules"
                    If mRulesKey <> fp & "|" & d("revision") Then
                        Set mRules = SKW_JParse(SKW_ReadText(fp))
                        mRulesKey = fp & "|" & d("revision")
                    End If
                    Set d("rules") = mRules
                Case "template": d("template") = fp
                Case "dictionary": d("dictionary") = fp
                Case "designs"            ' 1.66.0: table designs, Quick Parts, caption and page numbers (SKW_Designs)
                    If mDesKey <> fp & "|" & d("revision") Then
                        Set mDes = SKW_JParse(SKW_ReadText(fp))
                        mDesKey = fp & "|" & d("revision")
                    End If
                    Set d("designs") = mDes
            End Select
        End If
    Next
    If d("rules") Is Nothing Then Set d("rules") = CreateObject("Scripting.Dictionary")
    d("ok") = True
    d("key") = SKW_CacheSource(fso) & "|" & d("revision")
    Exit Sub
Fail:
    d("ok") = False
End Sub

Private Function SKW_ReadText(ByVal path As String) As String
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile path
    SKW_ReadText = st.ReadText
    st.Close
End Function

' --- A small JSON reader (objects become Dictionaries, arrays Collections, numbers text) ---
Private Function SKW_J(ByVal o As Variant, ByVal k As String) As String
    If Not IsObject(o) Then Exit Function
    If TypeName(o) <> "Dictionary" Then Exit Function
    If Not o.Exists(k) Then Exit Function
    If IsObject(o(k)) Then Exit Function
    If IsNull(o(k)) Then Exit Function
    SKW_J = CStr(o(k))
End Function

' 1.33.1 (WF2): a UTF-8 text file, for tools that must not need the Stationkeeper Macros menu module.
Public Function SKW_ReadUtf8(ByVal path As String) As String
    SKW_ReadUtf8 = SKW_ReadText(path)
End Function

' A JSON object or list as a Dictionary or Collection, or Nothing when the text is not JSON.
Public Function SKW_Json(ByVal s As String) As Object
    On Error Resume Next
    Set SKW_Json = SKW_JParse(s)
    If Err.Number <> 0 Then Set SKW_Json = Nothing
End Function

' A sentence for a report that names the Global Standards: the effort's own workbook is laid over them, or an effort is
' linked and its workbook was not found, not read (1.76.0) or not looked for (1.77.0); "" when there is no effort. It starts with no space and ends with none.
Public Function SKW_EffortOver() As String
    Dim has As Boolean
    has = Not (SKW_Workbook() Is Nothing)          ' first, on its own: it sets what is read below
    If has And mEffLaid Then
        SKW_EffortOver = "The " & IIf(mEffKind = "Program Standards", "program's", "effort's") & " own standards, " & Mid$(mEffPath, InStrRev(mEffPath, "\") + 1) & ", are laid over them. A cell left empty there keeps the Global value."
    ElseIf has And Len(mEffPath) > 0 And mEffStamp <> 0 Then
        SKW_EffortOver = "The effort's own standards, " & Mid$(mEffPath, InStrRev(mEffPath, "\") + 1) & ", could not be read, so these are the Global Standards and the effort may differ."
    ElseIf Not has And SKW_Effort()("ok") Then             ' 1.77.0 (D119): nothing was looked for
        SKW_EffortOver = "An effort is linked (" & SKW_Effort()("effort") & "), but no Global Standards workbook is chosen, so its own standards were not looked for."
    ElseIf SKW_Effort()("ok") Then
        SKW_EffortOver = "An effort is linked (" & SKW_Effort()("effort") & "): its own standards workbook was not found beside the document or pointed to, so these are the Global Standards and the effort may differ."
    End If
End Function

' When the standards workbook was last changed, for a report's first lines. "" with no workbook.
Public Function SKW_StdChanged() As String
    If SKW_Workbook() Is Nothing Then Exit Function
    SKW_StdChanged = Mid$(mStdPath, InStrRev(mStdPath, "\") + 1) & " changed " & Format$(mStdStamp, "yyyy-mm-dd hh:nn")
End Function

Private Function SKW_JParse(ByVal s As String) As Object
    Dim pos As Long, v As Variant
    pos = 1
    SKW_JValue v, s, pos
    Set SKW_JParse = v
End Function

Private Sub SKW_JSkip(ByRef s As String, pos As Long)
    Do While pos <= Len(s)
        Select Case Mid$(s, pos, 1)
            Case " ", vbTab, vbCr, vbLf, ChrW$(&HFEFF): pos = pos + 1
            Case Else: Exit Do
        End Select
    Loop
End Sub

Private Sub SKW_JValue(ByRef v As Variant, ByRef s As String, pos As Long)
    Dim num As String, d As Object, c As Collection, k As String, x As Variant
    SKW_JSkip s, pos
    If pos > Len(s) Then Err.Raise vbObjectError + 7, SKW_APP, "JSON ends too early."
    Select Case Mid$(s, pos, 1)
        Case "{"
            Set d = CreateObject("Scripting.Dictionary")
            pos = pos + 1
            Do
                SKW_JSkip s, pos
                If pos > Len(s) Then Err.Raise vbObjectError + 7, SKW_APP, "JSON ends too early."
                If Mid$(s, pos, 1) = "}" Then pos = pos + 1: Exit Do
                If Mid$(s, pos, 1) = "," Then pos = pos + 1: SKW_JSkip s, pos
                k = SKW_JString(s, pos)
                SKW_JSkip s, pos
                If Mid$(s, pos, 1) <> ":" Then Err.Raise vbObjectError + 7, SKW_APP, "JSON is missing a colon."
                pos = pos + 1
                SKW_JValue x, s, pos
                If IsObject(x) Then Set d(k) = x Else d(k) = x
            Loop
            Set v = d
        Case "["
            Set c = New Collection
            pos = pos + 1
            Do
                SKW_JSkip s, pos
                If pos > Len(s) Then Err.Raise vbObjectError + 7, SKW_APP, "JSON ends too early."
                If Mid$(s, pos, 1) = "]" Then pos = pos + 1: Exit Do
                If Mid$(s, pos, 1) = "," Then pos = pos + 1: SKW_JSkip s, pos
                SKW_JValue x, s, pos
                c.Add x
            Loop
            Set v = c
        Case """": v = SKW_JString(s, pos)
        Case "t": v = True: pos = pos + 4
        Case "f": v = False: pos = pos + 5
        Case "n": v = Null: pos = pos + 4
        Case Else
            Do While pos <= Len(s) And InStr("+-0123456789.eE", Mid$(s, pos, 1)) > 0
                num = num & Mid$(s, pos, 1)
                pos = pos + 1
            Loop
            If Len(num) = 0 Then Err.Raise vbObjectError + 7, SKW_APP, "JSON has something unexpected at character " & pos & "."
            v = num
    End Select
End Sub

Private Function SKW_JString(ByRef s As String, pos As Long) As String
    Dim out As String, ch As String
    If Mid$(s, pos, 1) <> """" Then Err.Raise vbObjectError + 7, SKW_APP, "JSON expected text at character " & pos & "."
    pos = pos + 1
    Do While pos <= Len(s)
        ch = Mid$(s, pos, 1)
        If ch = """" Then
            pos = pos + 1
            SKW_JString = out
            Exit Function
        ElseIf ch = "\" Then
            pos = pos + 1
            ch = Mid$(s, pos, 1)
            Select Case ch
                Case "n": out = out & vbCrLf
                Case "r", "b", "f"
                Case "t": out = out & vbTab
                Case "u"
                    out = out & ChrW$(CLng("&H" & Mid$(s, pos + 1, 4)))
                    pos = pos + 4
                Case Else: out = out & ch
            End Select
        Else
            out = out & ch
        End If
        pos = pos + 1
    Loop
    Err.Raise vbObjectError + 7, SKW_APP, "JSON has text that never ends."
End Function

' Every sheet: lower-case sheet name -> Collection of rows (lower-case header -> text).
Private Function SKW_ReadWorkbook(ByVal path As String) As Object
    Dim xl As Object, wb As Object, ws As Object, v As Variant, r As Long, c As Long, res As Object
    Dim rows As Collection, d As Object, h As String, hasAny As Boolean, ed As String, was As Boolean
    Set res = CreateObject("Scripting.Dictionary")
    was = mProgOn                       ' a tool's own progress box stays; one opened only for this read closes after it
    SKW_StdError = ""
    mReadKind = ""
    mReadOwner = ""
    mReadStarts = ""
    On Error GoTo Fail
    SKW_Status "Reading the standards workbook..."
    Set xl = CreateObject("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    Set wb = xl.Workbooks.Open(FileName:=path, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
    For Each ws In wb.Worksheets
        If LCase$(Trim$(ws.Name)) = "read me" Then SKW_ReadMeLines ws.Range("A1:C40").Value, mReadKind, mReadOwner, mReadStarts
        v = ws.UsedRange.Value
        Set rows = New Collection
        If IsArray(v) Then
            For r = LBound(v, 1) + 1 To UBound(v, 1)
                Set d = CreateObject("Scripting.Dictionary")
                hasAny = False
                For c = LBound(v, 2) To UBound(v, 2)
                    h = LCase$(Trim$(SKW_Cell(v(LBound(v, 1), c))))
                    If Len(h) > 0 Then
                        d(h) = Trim$(SKW_Cell(v(r, c)))
                        If Len(d(h)) > 0 Then hasAny = True
                    End If
                Next
                If hasAny Then
                    SKW_OldNames LCase$(Trim$(ws.Name)), d
                    rows.Add d
                End If
            Next
        End If
        Set res(LCase$(Trim$(ws.Name))) = rows
    Next
    wb.Close False
    xl.Quit
    If Not was Then SKW_Status ""
    Set SKW_ReadWorkbook = res
    Exit Function
Fail:
    ed = Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    If Not xl Is Nothing Then xl.Quit
    Set SKW_ReadWorkbook = Nothing
    SKW_StdError = ed
    SKW_Say "Could not read the standards workbook (" & ed & ")."
End Function

' ---------------------------------------------------------------------
' 1.24.0: plain column names beside the code-like ones (agreed in principle 2026-11-19; the list is not final).
' The tools ask for a column by its older name. A workbook that names the column the new way is read the same:
' each new name is also given its older name when a row is read. Nothing is written under a new name yet.
' ---------------------------------------------------------------------
' The pairs for a tab, as new=old|new=old, or "".
Public Function SKW_NewNames(ByVal tabName As String) As String
    Select Case LCase$(Trim$(tabName))
        Case "table looks"
            SKW_NewNames = "alignment=align|vertical alignment=valign|repeat as header row=repeat|shading (hex, or none)=fill|" & _
                "edge above=edges: top|edge below=edges: bottom|edge left=edges: left|edge right=edges: right|" & _
                "edge inside, vertical=edges: inside v|edge between columns=edges: inside v|row style=tag style|recognized by=recognize"
        Case "table types"
            SKW_NewNames = "alignment=align|width (%)=width pct|cell margin top (pt)=cell margins: top|cell margin bottom (pt)=cell margins: bottom|" & _
                "cell margin left (pt)=cell margins: left|cell margin right (pt)=cell margins: right"
        Case "heading numbering"
            SKW_NewNames = "number format=fmt|number text=text|number at (in)=number at|text at (in)=text at"
        Case "list numbering"
            SKW_NewNames = "number format=fmt|number text=text|left indent (in)=left indent (pt)|hanging (in)=hanging (pt)"
    End Select
End Function

' ---------------------------------------------------------------------
' 1.26.0: a choice is written in the words Word itself shows (column list rule 6: Justified, Exactly, 1, 2, 3).
' The older words are still read. Two cells are compared by what they mean, not by their text, so "both" and
' "Justified" are the same alignment. The words are the app's own (bookshape.py _FMT, _ALIGN, _RULE, 4.57.0).
' ---------------------------------------------------------------------
' What a choice means, as one word ("" when the column is not a choice or the word is not known).
Public Function SKW_ChoiceMeaning(ByVal col As String, ByVal v As Variant) As String
    Dim t As String, k As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then t = "" Else t = Trim$(CStr(v))
    Do While InStr(t, "  ") > 0: t = Replace(t, "  ", " "): Loop
    k = LCase$(t)
    Select Case LCase$(Trim$(col))
        Case "alignment", "align"
            Select Case k
                Case "left": SKW_ChoiceMeaning = "left"
                Case "centered", "center", "centre": SKW_ChoiceMeaning = "center"
                Case "right": SKW_ChoiceMeaning = "right"
                Case "justified", "both", "justify": SKW_ChoiceMeaning = "both"
            End Select
        Case "line rule"
            Select Case k
                Case "", "multiple": SKW_ChoiceMeaning = "multiple"
                Case "exactly", "exact": SKW_ChoiceMeaning = "exact"
                Case "at least", "atleast": SKW_ChoiceMeaning = "atleast"
            End Select
        Case "fmt", "number format"
            ' Word's words differ only by letter case (I, II, III and i, ii, iii), so they are matched as written, as the app does.
            Select Case t
                Case "1, 2, 3": SKW_ChoiceMeaning = "decimal"
                Case "I, II, III": SKW_ChoiceMeaning = "upperroman"
                Case "i, ii, iii": SKW_ChoiceMeaning = "lowerroman"
                Case "A, B, C": SKW_ChoiceMeaning = "upperletter"
                Case "a, b, c": SKW_ChoiceMeaning = "lowerletter"
                Case Else
                    Select Case k
                        Case "decimal", "upperroman", "lowerroman", "upperletter", "lowerletter", "bullet": SKW_ChoiceMeaning = k
                    End Select
            End Select
    End Select
End Function

' A choice in the app's own older word, for the one place a column has no cell of its own: Other Word settings,
' which the app reads as it is (standardsbook.py, 4.57.0) and does not take Word's words in. Multiple is "" there
' (the app holds no line rule for it). A value that is not a known choice is given back unchanged.
Public Function SKW_ChoiceOld(ByVal col As String, ByVal v As Variant) As Variant
    Dim m As String
    m = SKW_ChoiceMeaning(col, v)
    SKW_ChoiceOld = v
    If Len(m) = 0 Then Exit Function
    Select Case m
        Case "multiple": SKW_ChoiceOld = ""
        Case "atleast": SKW_ChoiceOld = "atLeast"
        Case "upperroman": SKW_ChoiceOld = "upperRoman"
        Case "lowerroman": SKW_ChoiceOld = "lowerRoman"
        Case "upperletter": SKW_ChoiceOld = "upperLetter"
        Case "lowerletter": SKW_ChoiceOld = "lowerLetter"
        Case Else: SKW_ChoiceOld = m
    End Select
End Function

' 1.31.0: an agreed choice word as the app holds it in Other Word settings, for a workbook with no column for it:
' Type in lower case, List as numbering (standardsbook and stylecells, 4.109.0); the other agreed words as they are.
Public Function SKW_ChoiceHeld(ByVal tabName As String, ByVal col As String, ByVal v As Variant) As Variant
    SKW_ChoiceHeld = v
    If LCase$(Trim$(tabName)) = "styles" And LCase$(Trim$(col)) = "type" Then
        Select Case SKW_ChoiceWord(tabName, col, v)
            Case "Paragraph": SKW_ChoiceHeld = "paragraph"
            Case "Character": SKW_ChoiceHeld = "character"
            Case "Table": SKW_ChoiceHeld = "table"
            Case "List": SKW_ChoiceHeld = "numbering"
        End Select
    End If
End Function

' True when two cells of a choice column mean the same thing. A column that is not a choice, or a word that is
' not known, is never the same here, so the caller compares the text as before.
Public Function SKW_SameChoice(ByVal tabName As String, ByVal col As String, ByVal a As Variant, ByVal b As Variant) As Boolean
    Dim ma As String
    ma = SKW_ChoiceMeaning(col, a)
    If Len(ma) = 0 Then
        ' 1.30.0: the choice columns agreed 2026-12-03 (Type, Outline level and the rest), by their tab.
        ma = SKW_ChoiceWord(tabName, col, a)
        If Len(ma) = 0 Or ma = "?" Or Not SKW_IsChoiceColumn(tabName, col) Then Exit Function
        SKW_SameChoice = (ma = SKW_ChoiceWord(tabName, col, b))
        Exit Function
    End If
    SKW_SameChoice = (ma = SKW_ChoiceMeaning(col, b))
End Function

' ---------------------------------------------------------------------
' 1.30.0: the forms agreed 2026-12-03 (shared shapes point 4; the column lists page, "Agreed 2026-12-03"; Nicholas,
' about 10:16 MT, "As proposed (Recommended)" to each): a Tab stops cell, a border cell, and the words of nine choice
' columns. They are read here with the older forms. Nothing is written in them yet: the app's FS3 writes them first,
' then Capture. A part that is not understood is never guessed at: the reader says why, and Check This Workbook names
' its tab, row and column.
' ---------------------------------------------------------------------
' True when a column of a tab is one of the choice columns agreed 2026-12-03 (with its older name).
Public Function SKW_IsChoiceColumn(ByVal tabName As String, ByVal col As String) As Boolean
    Select Case LCase$(Trim$(tabName)) & "|" & LCase$(Trim$(col))
        Case "styles|type", "styles|outline level", "styles|superscript or subscript", "styles|theme font", _
             "table looks|vertical alignment", "table looks|valign", "page setups|orientation", "page setups|orient", _
             "table types|caption position", "captions|separator", "page numbering|separator", "phrases|level"
            SKW_IsChoiceColumn = True
    End Select
End Function

' A cell of an agreed choice column as its agreed word (Paragraph, Level 3, Top, Em dash, Avoid ...), whichever form it
' is written in and in any letter case. "" for a blank cell, "?" for a word that is not one of the column's, and the
' value as it is for a column that is not one of them.
Public Function SKW_ChoiceWord(ByVal tabName As String, ByVal col As String, ByVal v As Variant) As String
    Dim t As String, k As String, n As Long
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then t = "" Else t = Trim$(CStr(v))
    If Not SKW_IsChoiceColumn(tabName, col) Then SKW_ChoiceWord = t: Exit Function
    If Len(t) = 0 Then Exit Function
    Do While InStr(t, "  ") > 0: t = Replace(t, "  ", " "): Loop
    k = LCase$(t)
    SKW_ChoiceWord = "?"
    Select Case LCase$(Trim$(col))
        Case "type"
            Select Case k
                Case "paragraph": SKW_ChoiceWord = "Paragraph"
                Case "character": SKW_ChoiceWord = "Character"
                Case "table": SKW_ChoiceWord = "Table"
                Case "list", "numbering": SKW_ChoiceWord = "List"      ' numbering: Word's own name for a list style
            End Select
        Case "outline level"
            ' A bare number is not read: Word's XML counts from 0 and its windows from 1, so it would be a guess.
            If k = "body text" Or k = "bodytext" Then
                SKW_ChoiceWord = "Body Text"
            ElseIf k Like "level #" Or k Like "level#" Then
                n = CLng(Right$(k, 1))
                If n >= 1 And n <= 9 Then SKW_ChoiceWord = "Level " & n
            End If
        Case "superscript or subscript"
            Select Case k
                Case "superscript": SKW_ChoiceWord = "Superscript"
                Case "subscript": SKW_ChoiceWord = "Subscript"
            End Select
        Case "theme font"
            Select Case k
                Case "body", "+body": SKW_ChoiceWord = "Body"
                Case "headings", "+headings": SKW_ChoiceWord = "Headings"
            End Select
        Case "vertical alignment", "valign"
            Select Case k
                Case "top": SKW_ChoiceWord = "Top"
                Case "center", "centre", "centered", "middle": SKW_ChoiceWord = "Center"
                Case "bottom": SKW_ChoiceWord = "Bottom"
            End Select
        Case "orientation", "orient"
            Select Case k
                Case "portrait": SKW_ChoiceWord = "Portrait"
                Case "landscape": SKW_ChoiceWord = "Landscape"
            End Select
        Case "caption position"
            Select Case k
                Case "above": SKW_ChoiceWord = "Above"
                Case "below": SKW_ChoiceWord = "Below"
            End Select
        Case "separator"
            ' The older form is the mark itself, as the app and the macros wrote it before.
            Select Case k
                Case "hyphen", "-", Chr$(30), ChrW$(8209): SKW_ChoiceWord = "Hyphen"
                Case "period", ".": SKW_ChoiceWord = "Period"
                Case "colon", ":": SKW_ChoiceWord = "Colon"
                Case "em dash", "emdash", ChrW$(8212): SKW_ChoiceWord = "Em dash"
                Case "en dash", "endash", ChrW$(8211): SKW_ChoiceWord = "En dash"
            End Select
        Case "level"
            Select Case k
                Case "banned": SKW_ChoiceWord = "Banned"
                Case "avoid": SKW_ChoiceWord = "Avoid"
            End Select
    End Select
End Function

' A caption's or a page number's separator as the mark it puts in the document: "Hyphen" gives "-", "Em dash" gives
' the em dash. A mark written as itself (the older form) is given back as it is, so a non-breaking hyphen stays one.
' A blank cell gives "". Anything else is given back as it is, as before 1.30.0.
Public Function SKW_SepText(ByVal v As Variant) As String
    Dim t As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    t = Trim$(CStr(v))
    Do While InStr(t, "  ") > 0: t = Replace(t, "  ", " "): Loop
    Select Case LCase$(t)
        Case "hyphen": SKW_SepText = "-"
        Case "period": SKW_SepText = "."
        Case "colon": SKW_SepText = ":"
        Case "em dash", "emdash": SKW_SepText = ChrW$(8212)
        Case "en dash", "endash": SKW_SepText = ChrW$(8211)
        Case Else: SKW_SepText = Trim$(CStr(v))
    End Select
End Function

' A number as the cell writes it: digits and one point, nothing else (no sign, no comma). Gives -1 when it is not.
Private Function SKW_PlainNumber(ByVal s As String) As Double
    Dim i As Long, ch As String, dots As Long, digits As Long
    SKW_PlainNumber = -1
    s = Trim$(s)
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch = "." Then
            dots = dots + 1
        ElseIf ch >= "0" And ch <= "9" Then
            digits = digits + 1
        Else
            Exit Function
        End If
    Next
    If dots > 1 Or digits = 0 Then Exit Function
    SKW_PlainNumber = Val(s)          ' Val always reads a point as the decimal mark
End Function

Private Function SKW_PtText(ByVal v As Double) As String
    Dim s As String
    s = Trim$(Str$(Round(v, 2)))
    If Left$(s, 1) = "." Then s = "0" & s
    SKW_PtText = s
End Function

' Text with its spaces trimmed and every run of spaces made one.
Private Function SKW_OneSpace(ByVal s As String) As String
    s = Trim$(s)
    Do While InStr(s, "  ") > 0: s = Replace(s, "  ", " "): Loop
    SKW_OneSpace = s
End Function

' A Tab stops cell (Styles and Table looks), read. Returns the stops in points, in the order written, each as
' "pt,kind,leader" with Word's numbers (kind: 0 Left, 1 Center, 2 Right, 3 Decimal, 4 Bar; leader: 0 none, 1 Dots,
' 2 Dashes, 3 Line, 4 Heavy, 5 Middle dot), or "pt,clear" for a stop the style clears from its base; joined by ";".
' bad: each part not understood and why, joined by "; ". The agreed form: 0.5; 3.25 Center; 6.5 Right Dots; Clear 0.5
' (inches, the kind, the leader). Also read: the inches alone of Table looks before 1.30.0 (0.5; 1.25), the app's
' lower-case words (6.5 right dots), and the app's bracket form in points ([[468.0, "right", "dot"]]).
Public Function SKW_TabStopsRead(ByVal spec As Variant, ByRef bad As String) As String
    Dim s As String, out As String, part As Variant, w() As String, words As Collection, i As Long
    Dim pos As Double, kind As Long, lead As Long, clr As Boolean, why As String, o As Object, st As Variant, one As String
    bad = ""
    On Error GoTo Odd
    If IsError(spec) Or IsNull(spec) Or IsEmpty(spec) Then Exit Function
    s = Trim$(CStr(spec))
    If Len(s) = 0 Then Exit Function
    If Left$(s, 1) = "[" Then
        ' The app's older form: a list of [points, kind, leader] in Word's own XML words.
        Set o = SKW_Json(s)
        If o Is Nothing Then bad = """" & s & """ is not a list of tab stops": Exit Function
        If TypeName(o) <> "Collection" Then bad = """" & s & """ is not a list of tab stops": Exit Function
        For Each st In o
            one = ""
            If Not IsObject(st) Then
                one = "a stop is not [position, kind, leader]"
            ElseIf TypeName(st) <> "Collection" Then
                one = "a stop is not [position, kind, leader]"
            ElseIf st.Count < 1 Then
                one = "a stop is empty"
            Else
                pos = SKW_PlainNumber(CStr(st(1)))
                kind = 0: lead = 0: clr = False
                If st.Count >= 2 Then
                    Select Case LCase$(CStr(st(2)))
                        Case "left", "start", "": kind = 0
                        Case "center": kind = 1
                        Case "right", "end": kind = 2
                        Case "decimal": kind = 3
                        Case "bar": kind = 4
                        Case "clear": clr = True
                        Case Else: one = """" & CStr(st(2)) & """ is not a kind of tab stop"
                    End Select
                End If
                If st.Count >= 3 And Len(one) = 0 Then
                    Select Case LCase$(CStr(st(3)))
                        Case "none", "": lead = 0
                        Case "dot": lead = 1
                        Case "hyphen": lead = 2
                        Case "underscore": lead = 3
                        Case "heavy": lead = 4
                        Case "middledot": lead = 5
                        Case Else: one = """" & CStr(st(3)) & """ is not a leader"
                    End Select
                End If
                If Len(one) = 0 And (pos <= 0 Or pos > 22 * 72) Then one = """" & CStr(st(1)) & """ is not a position in points from 0 to 1584"
            End If
            If Len(one) > 0 Then
                bad = bad & IIf(Len(bad) > 0, "; ", "") & one
            ElseIf clr Then
                out = out & IIf(Len(out) > 0, ";", "") & SKW_PtText(pos) & ",clear"
            Else
                out = out & IIf(Len(out) > 0, ";", "") & SKW_PtText(pos) & "," & kind & "," & lead
            End If
        Next
        SKW_TabStopsRead = out
        Exit Function
    End If
    ' The agreed form, and the app's lower-case words. A comma separates stops too, as the app reads it.
    For Each part In Split(Replace(s, ",", ";"), ";")
        If Len(Trim$(part)) > 0 Then
            Set words = New Collection
            w = Split(Trim$(Replace(Replace(part, """", " "), "in.", " ")), " ")
            For i = LBound(w) To UBound(w)
                Select Case LCase$(w(i))
                    Case "", "in", "inch", "inches"
                    Case Else: words.Add w(i)
                End Select
            Next
            why = "": clr = False: kind = 0: lead = 0
            i = 1
            If words.Count > 0 Then
                If LCase$(words(1)) = "clear" Then clr = True: i = 2
            End If
            If words.Count < i Then
                why = "no position in inches"
            Else
                pos = SKW_PlainNumber(words(i))
                If pos <= 0 Then
                    why = """" & words(i) & """ is not a position in inches"
                ElseIf pos > 22 Then
                    why = words(i) & " inches is past the widest page Word allows (22 inches)"
                End If
            End If
            If Len(why) = 0 Then
                For i = i + 1 To words.Count
                    Select Case LCase$(words(i))
                        Case "left": kind = 0
                        Case "center": kind = 1
                        Case "right": kind = 2
                        Case "decimal": kind = 3
                        Case "bar": kind = 4
                        Case "dots": lead = 1
                        Case "dashes": lead = 2
                        Case "line": lead = 3
                        Case "none": lead = 0
                        Case Else
                            why = """" & words(i) & """ is not a kind (Left, Center, Right, Decimal, Bar) or a leader (Dots, Dashes, Line)"
                            Exit For
                    End Select
                Next
                If Len(why) = 0 And clr And words.Count > 2 Then why = "a cleared stop is only Clear and its position"
            End If
            If Len(why) > 0 Then
                bad = bad & IIf(Len(bad) > 0, "; ", "") & """" & Trim$(part) & """: " & why
            ElseIf clr Then
                out = out & IIf(Len(out) > 0, ";", "") & SKW_PtText(pos * 72) & ",clear"
            Else
                out = out & IIf(Len(out) > 0, ";", "") & SKW_PtText(pos * 72) & "," & kind & "," & lead
            End If
        End If
    Next
    SKW_TabStopsRead = out
    Exit Function
Odd:
    SKW_TabStopsRead = ""
    bad = """" & s & """ could not be read as tab stops"
End Function

' A border cell (Border above, Border below, Border left, Border right), read. Returns "width|color|kind|distance":
' the width in points, the color as six hex digits or Automatic, the line kind as its agreed word, and the distance from
' the text in points ("" when Word's own is meant). "none" for a line taken away; "" for a blank cell. bad: why the cell
' is not understood. The agreed form: 0.5, 1F3864, Double, 4 (the last two may be left off: Single, Word's distance).
' Also read: the app's older form, width then color with a space (1 1F3864), and the bracket form [0.5, "8EA9DB"].
Public Function SKW_BorderRead(ByVal spec As Variant, ByRef bad As String) As String
    Dim s As String, a() As String, o As Object, n As Long, i As Long, wid As Double, col As String, kind As String, dist As String, d As Double
    bad = ""
    On Error GoTo Odd
    If IsError(spec) Or IsNull(spec) Or IsEmpty(spec) Then Exit Function
    s = Trim$(CStr(spec))
    If Len(s) = 0 Then Exit Function
    If LCase$(s) = "none" Then SKW_BorderRead = "none": Exit Function
    If Left$(s, 1) = "[" Then
        Set o = SKW_Json(s)
        If o Is Nothing Then bad = "it is not width, color": Exit Function
        If TypeName(o) <> "Collection" Then bad = "it is not width, color": Exit Function
        n = o.Count
        If n < 2 Or n > 4 Then bad = "it is not width, color": Exit Function
        ReDim a(0 To n - 1)
        For i = 1 To n
            a(i - 1) = Trim$(CStr(o(i)))
        Next
    ElseIf InStr(s, ",") > 0 Then
        a = Split(s, ",")
    Else
        a = Split(SKW_OneSpace(s), " ")
    End If
    n = UBound(a) - LBound(a) + 1
    If n < 2 Then bad = "it needs a width and a color, as 0.5, 1F3864": Exit Function
    If n > 4 Then bad = "it has more than four parts (width, color, line, distance)": Exit Function
    For i = LBound(a) To UBound(a)
        a(i) = Trim$(a(i))
    Next
    wid = SKW_PlainNumber(Replace(LCase$(a(0)), "pt", ""))
    Select Case wid
        Case 0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6
        Case Else
            bad = """" & a(0) & """ is not one of Word's line widths (0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6)": Exit Function
    End Select
    col = UCase$(Replace(a(1), "#", ""))
    If LCase$(col) = "automatic" Or LCase$(col) = "auto" Then
        col = "Automatic"
    ElseIf Not (Len(col) = 6 And col Like "[0-9A-F][0-9A-F][0-9A-F][0-9A-F][0-9A-F][0-9A-F]") Then
        bad = """" & a(1) & """ is not a color (six hex digits, or Automatic)": Exit Function
    End If
    kind = "Single"
    If n >= 3 Then
        Select Case LCase$(SKW_OneSpace(a(2)))
            Case "single", "solid": kind = "Single"
            Case "double": kind = "Double"
            Case "dotted", "dot": kind = "Dotted"
            Case "dashed", "dash": kind = "Dashed"
            Case "dash dot": kind = "Dash dot"
            Case "dash dot dot": kind = "Dash dot dot"
            Case "triple": kind = "Triple"
            Case "thick": kind = "Thick"
            Case Else
                bad = """" & a(2) & """ is not a line (Single, Double, Dotted, Dashed, Dash dot, Dash dot dot, Triple, Thick)": Exit Function
        End Select
    End If
    If n >= 4 Then
        d = SKW_PlainNumber(Replace(LCase$(a(3)), "pt", ""))
        If d < 0 Or d > 31 Then bad = """" & a(3) & """ is not a distance from the text in points (0 to 31)": Exit Function
        dist = SKW_PtText(d)
    End If
    SKW_BorderRead = SKW_PtText(wid) & "|" & col & "|" & kind & "|" & dist
    Exit Function
Odd:
    SKW_BorderRead = ""
    bad = "it could not be read as a border"
End Function

' Gives a row its older column names beside the new ones. A value already under the older name is kept.
Public Sub SKW_OldNames(ByVal tabName As String, ByVal d As Object)
    Dim pairs As String, v As Variant, p As Long, nw As String, od As String
    pairs = SKW_NewNames(tabName)
    If Len(pairs) = 0 Then Exit Sub
    For Each v In Split(pairs, "|")
        p = InStr(v, "=")
        nw = Left$(v, p - 1): od = Mid$(v, p + 1)
        If d.Exists(nw) Then
            If Not d.Exists(od) Then
                d(od) = d(nw)
            ElseIf Len(d(od)) = 0 Then
                d(od) = d(nw)
            End If
        End If
    Next
End Sub

Private Function SKW_Cell(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    SKW_Cell = CStr(v)
End Function

Public Function SKW_Rows(ByVal sheet As String) As Collection
    Dim s As Object
    Set s = SKW_Std()
    If s Is Nothing Then Set SKW_Rows = New Collection: Exit Function
    If s.Exists(LCase$(sheet)) Then Set SKW_Rows = s(LCase$(sheet)) Else Set SKW_Rows = New Collection
End Function

' ---------------------------------------------------------------------
' 1.32.0: the Styles tab is keyed by Name and Set together (his answer to U2, 2026-12-03 about 22:20 MT, "Name and Set
' (Recommended)"; the column lists page, rule 9). A blank Set means in every style set. Which row a name's style comes
' from is read as Stationkeeper 4.110.0 reads it (stylerows.set_rows): the row with a blank Set is the standard's, else
' the name's first row; every other row of that name is a set's own row, for that set only.
' ---------------------------------------------------------------------
' The style set the document in front uses: the Style set cell of the Templates tab's row named for the template the
' document is attached to (decisions 157 and 158: a template names one style set). "" when no Approved row of that
' name is on the tab, the row names no set, or there is no document. tpl: the template's name, as it was looked for.
Public Function SKW_StyleSetInUse(ByVal d As Object, Optional ByRef tpl As String) As String
    Dim r As Object, nm As String, stt As String
    tpl = ""
    On Error Resume Next
    If Len(SKW_TestTemplate) > 0 Then
        tpl = SKW_TestTemplate
    ElseIf Not d Is Nothing Then
        tpl = d.AttachedTemplate.Name
    End If
    On Error GoTo 0
    If InStrRev(tpl, ".") > 1 Then tpl = Left$(tpl, InStrRev(tpl, ".") - 1)
    tpl = Trim$(tpl)
    If Len(tpl) = 0 Then Exit Function
    For Each r In SKW_Rows("Templates")
        nm = "": stt = ""
        If r.Exists("name") Then nm = Trim$(r("name"))
        If r.Exists("status") Then stt = LCase$(Trim$(r("status")))
        If StrComp(nm, tpl, vbTextCompare) = 0 And (stt = "" Or stt = "approved") Then
            If r.Exists("style set") Then SKW_StyleSetInUse = Trim$(r("style set"))
            Exit Function
        End If
    Next
End Function

' The row of a style that a style set uses, from the Styles tab's rows: the set's own row; else the name's row with a
' blank Set (in every set). With no set named: the blank-Set row, else the name's first row, as the app reads the
' standard's row. Nothing when the set has none: a row that only other sets hold is not this set's.
Public Function SKW_StyleRowFor(ByVal rows As Collection, ByVal styleName As String, ByVal setName As String) As Object
    Dim r As Object, nm As String, st As String, first As Object, common As Object
    styleName = Trim$(styleName): setName = Trim$(setName)
    If Len(styleName) = 0 Then Exit Function
    For Each r In rows
        nm = "": st = ""
        If r.Exists("name") Then nm = Trim$(r("name"))
        If r.Exists("set") Then st = Trim$(r("set"))
        If StrComp(nm, styleName, vbTextCompare) = 0 Then
            If first Is Nothing Then Set first = r
            If Len(st) = 0 Then
                If common Is Nothing Then Set common = r
            ElseIf Len(setName) > 0 And StrComp(st, setName, vbTextCompare) = 0 Then
                Set SKW_StyleRowFor = r
                Exit Function
            End If
        End If
    Next
    If Not common Is Nothing Then Set SKW_StyleRowFor = common: Exit Function
    If Len(setName) = 0 Then Set SKW_StyleRowFor = first
End Function

' A sheet's rows from the standards workbook alone, with no effort's rules laid over it.
Public Function SKW_WbRows(ByVal sheet As String) As Collection
    Dim w As Object
    Set w = SKW_Workbook()
    Set SKW_WbRows = New Collection
    If w Is Nothing Then Exit Function
    If w.Exists(LCase$(sheet)) Then Set SKW_WbRows = w(LCase$(sheet))
End Function

' ---------------------------------------------------------------------
' Stationkeeper Admins (1.20.0). One list, kept by the app's Global Standards workbook on the sheet
' "Stationkeeper Admins" (column Name). The tools that change the Global Standards are for the people on it.
' With no list yet, the admin tools show for everyone. This is a shared way of working, not a lock.
' ---------------------------------------------------------------------
' The names on the list as |a|b|, or "" when there is no workbook, no sheet or no name.
' Kept per workbook file and date on this PC, so opening the menu does not read the workbook again.
Public Function SKW_AdminNames() As String
    Dim p As String, fileAt As Date, ck As String, kept As String, r As Object, nm As String, s As String, ks As Variant
    p = SKW_StandardsPath()
    If Len(p) = 0 Then Exit Function
    On Error Resume Next
    fileAt = FileDateTime(p)
    If Err.Number <> 0 Then Exit Function
    On Error GoTo 0
    ck = p & "|" & Format$(fileAt, "yyyymmddhhnnss")
    kept = GetSetting(SKW_APP, "Admins", ThisDocument.Name, "")
    If Left$(kept, Len(ck) + 1) = ck & vbTab Then SKW_AdminNames = Mid$(kept, Len(ck) + 2): Exit Function
    If SKW_Workbook() Is Nothing Then Exit Function
    For Each r In SKW_WbRows(SKW_ADMIN_SHEET)
        nm = ""
        If r.Exists("name") Then
            nm = r("name")
        ElseIf r.Count > 0 Then
            ks = r.Keys
            nm = r(ks(0))
        End If
        nm = Trim$(Replace(nm, "|", " "))
        If Len(nm) > 0 Then s = s & "|" & nm
    Next
    If Len(s) > 0 Then s = s & "|"
    SaveSetting SKW_APP, "Admins", ThisDocument.Name, ck & vbTab & s
    SKW_AdminNames = s
End Function

' The person at the PC, by both names the PC knows without a network: the Windows user name and Word's user name.
Public Function SKW_Me() As String
    If Len(SKW_TestUser) > 0 Then SKW_Me = "|" & SKW_TestUser & "|": Exit Function
    SKW_Me = "|" & Environ$("USERNAME") & "|" & Application.UserName & "|"
End Function

Public Function SKW_IsAdmin() As Boolean
    Dim adm As String, who As Variant, i As Long
    adm = SKW_AdminNames()
    If Len(adm) = 0 Then SKW_IsAdmin = True: Exit Function
    who = Split(SKW_Me(), "|")
    For i = LBound(who) To UBound(who)
        If Len(Trim$(who(i))) > 0 Then
            If InStr(1, adm, "|" & Trim$(who(i)) & "|", vbTextCompare) > 0 Then SKW_IsAdmin = True: Exit Function
        End If
    Next
End Function

' A few words for the menu's Global Standards line, and a sentence for its tip.
Public Function SKW_AdminTag() As String
    If Len(SKW_StandardsPath()) = 0 Then Exit Function
    If Len(SKW_AdminNames()) = 0 Then
        SKW_AdminTag = "no admin list yet"
    ElseIf SKW_IsAdmin() Then
        SKW_AdminTag = "you are an admin"
    End If
End Function

Public Function SKW_AdminNote() As String
    If Len(SKW_StandardsPath()) = 0 Then Exit Function
    If Len(SKW_AdminNames()) = 0 Then
        SKW_AdminNote = "The Global Standards have no Stationkeeper Admins list yet, so the admin tools show for everyone."
    ElseIf SKW_IsAdmin() Then
        SKW_AdminNote = "You are listed as a Stationkeeper Admin. The admin tools show."
    Else
        SKW_AdminNote = "You are not listed as a Stationkeeper Admin. The tools that change the Global Standards are hidden."
    End If
End Function

' The tools the menu leaves out for this person, as |Module.Macro|...|, or "".
Public Function SKW_AdminHiddenList() As String
    If Not SKW_IsAdmin() Then SKW_AdminHiddenList = SKW_ADMIN_TOOLS
End Function

Public Function SKW_NotAdminMsg() As String
    SKW_NotAdminMsg = "You are not listed as a Stationkeeper Admin. This tool changes the Global Standards, so it is for the people on the " & _
        SKW_ADMIN_SHEET & " sheet of the workbook. Nothing was written."
End Function

' True when this person may run an admin tool; otherwise says why.
Public Function SKW_AdminGate() As Boolean
    If SKW_IsAdmin() Then SKW_AdminGate = True: Exit Function
    SKW_Say SKW_NotAdminMsg()
End Function

Public Function SKW_Setting(ByVal key As String, ByVal dflt As String) As String
    Dim r As Object, nm As String
    SKW_Setting = dflt
    For Each r In SKW_Rows("Settings")
        ' The tools' own workbook names the column Setting; the Stationkeeper app's workbook names it Name.
        nm = ""
        If r.Exists("setting") Then nm = r("setting")
        If Len(nm) = 0 And r.Exists("name") Then nm = r("name")
        If LCase$(nm) = LCase$(key) Then
            If r.Exists("value") Then
                If Len(r("value")) > 0 Then SKW_Setting = r("value")
            End If
            Exit Function
        End If
    Next
End Function

' 1.51.0 (RF1 of claude/stationkeeper-rules-direction.md, his card of 2026-12-20 16:35 MT, "Yes, macros flag on every
' run"): the linked effort's standard rules set for this effort, as Stationkeeper 4.268.0 writes them (the Rules list's
' "set for effort", "standard" and "effort value"), in one line: "2 rule(s) set for this effort: rule: value (standard:
' X); ...". "" when no effort is linked or none is set (the Global Standards workbook never sets one).
Public Function SKW_EffortSetRules() As String
    Dim r As Object, s As String, n As Long, rule As String
    On Error GoTo Done
    If Not SKW_FromEffort("Rules") Then Exit Function
    For Each r In SKW_Rows("Rules")
        If SKW_IsYes(SetFld(r, "set for effort")) Then
            n = n + 1
            rule = SetFld(r, "rule")
            If Right$(rule, 1) = "." Then rule = Left$(rule, Len(rule) - 1)
            s = s & IIf(n > 1, "; ", "") & rule & ": " & SetFld(r, "effort value") & " (standard: " & SetFld(r, "standard") & ")"
        End If
    Next
    If n > 0 Then SKW_EffortSetRules = n & " rule(s) set for this effort: " & s & "."
Done:
End Function

' A tool's message with the effort's rules set for the effort named first (SKW_Say and SKW_Show).
Public Function SKW_WithSetNote(ByVal msg As String) As String
    Dim t As String
    t = SKW_EffortSetRules()
    If Len(t) > 0 Then SKW_WithSetNote = t & vbCr & vbCr & msg Else SKW_WithSetNote = msg
End Function

Private Function SetFld(ByVal r As Object, ByVal k As String) As String
    If r Is Nothing Then Exit Function
    If r.Exists(k) Then SetFld = Trim$(CStr(r(k)))
End Function

Public Function SKW_IsYes(ByVal v As String) As Boolean
    Select Case LCase$(Trim$(v))
        Case "yes", "y", "true", "1": SKW_IsYes = True
    End Select
End Function

' One column of a sheet as a list of non-blank values.
Public Function SKW_Column(ByVal sheet As String, ByVal col As String) As Collection
    Dim c As New Collection, r As Object
    For Each r In SKW_Rows(sheet)
        If r.Exists(LCase$(col)) Then
            If Len(r(LCase$(col))) > 0 Then c.Add r(LCase$(col))
        End If
    Next
    Set SKW_Column = c
End Function

Public Function SKW_InList(ByVal c As Collection, ByVal s As String) As Boolean
    Dim v As Variant
    For Each v In c
        If LCase$(v) = LCase$(s) Then SKW_InList = True: Exit Function
    Next
End Function

Public Function SKW_SplitList(ByVal s As String) As Collection
    Dim c As New Collection, v As Variant
    For Each v In Split(Replace(s, ";", ","), ",")
        If Len(Trim$(v)) > 0 Then c.Add Trim$(v)
    Next
    Set SKW_SplitList = c
End Function

' Placeholders: the effort's or the workbook's list, else the defaults.
Public Function SKW_Placeholders() As Collection
    Dim c As Collection, v As Variant
    Set c = SKW_Column("Placeholders", "Text")
    If c.Count = 0 And Not SKW_FromEffort("Placeholders") Then
        For Each v In Array("TBD", "TBR", "TBS", "XXX", "[insert", "Lorem ipsum", "<<", ">>", "???", _
                            "Click or tap here to enter text")
            c.Add v
        Next
    End If
    Set SKW_Placeholders = c
End Function

' A style's font name, with theme fonts resolved (+Body, +Headings).
Public Function SKW_StyleFont(ByVal d As Object, ByVal st As Object) As String
    Dim n As String
    On Error Resume Next
    n = st.Font.Name
    If Left$(n, 1) = "+" Then
        If InStr(LCase$(n), "head") > 0 Then
            n = d.DocumentTheme.ThemeFontScheme.MajorFont(1).Name
        Else
            n = d.DocumentTheme.ThemeFontScheme.MinorFont(1).Name
        End If
    End If
    SKW_StyleFont = n
End Function

' The paragraph style of a range, read without touching Word's undo list.
' (Reading Paragraph.Style from VBA adds a "VBA-Paragraph.Style" step to Undo; Range.ParagraphStyle does not.)
Public Function SKW_ParaStyle(ByVal r As Object) As Object
    On Error Resume Next
    Set SKW_ParaStyle = r.ParagraphStyle
    ' A range holding field codes (a table of contents, say) can answer Nothing: ask its paragraph mark.
    If SKW_ParaStyle Is Nothing Then Set SKW_ParaStyle = r.Paragraphs(1).Range.Characters.Last.ParagraphStyle
    If SKW_ParaStyle Is Nothing Then Set SKW_ParaStyle = r.Paragraphs(1).Style
End Function

Public Function SKW_ParaStyleName(ByVal r As Object) As String
    Dim st As Object
    Set st = SKW_ParaStyle(r)
    If Not st Is Nothing Then SKW_ParaStyleName = st.NameLocal
End Function

' A style by name, or Nothing.
Public Function SKW_GetStyle(ByVal d As Object, ByVal nm As String) As Object
    On Error Resume Next
    Set SKW_GetStyle = d.Styles(nm)
End Function

' Ranges of a paragraph or character style in one story (Find, not a paragraph loop).
Public Function SKW_StyleRanges(ByVal story As Object, ByVal st As Object, Optional ByVal limit As Long = 100000) As Collection
    Dim c As New Collection, f As Object, lastStart As Long
    Set f = story.Duplicate
    On Error GoTo Done
    With f.Find
        .ClearFormatting
        .Text = ""
        .Format = True
        .Style = st
        .Forward = True
        .Wrap = wdFindStop
        .MatchWildcards = False
    End With
    lastStart = -1
    Do While f.Find.Execute
        ' 1.33.1 (WF2): only forward, and only inside the story. Word's Find can go back to an earlier match (text in a
        ' field or a content control) or run past a short range; either made a search run until the limit.
        If f.Start <= lastStart Or f.Start < story.Start Or f.End > story.End Then Exit Do
        lastStart = f.Start
        c.Add f.Duplicate
        If c.Count >= limit Then Exit Do
        If f.End >= story.End Then Exit Do
        f.Collapse wdCollapseEnd
    Loop
Done:
    Set SKW_StyleRanges = c
End Function

' Ranges of a piece of text in one story.
Public Function SKW_TextRanges(ByVal story As Object, ByVal txt As String, ByVal wholeWord As Boolean, _
                               ByVal matchCase As Boolean, Optional ByVal wildcards As Boolean = False, _
                               Optional ByVal limit As Long = 5000) As Collection
    Dim c As New Collection, f As Object, lastStart As Long
    Set f = story.Duplicate
    On Error GoTo Done
    With f.Find
        .ClearFormatting
        .Text = txt
        .Format = False
        .Forward = True
        .Wrap = wdFindStop
        .MatchWildcards = wildcards
        If Not wildcards Then
            .MatchWholeWord = wholeWord
            .MatchCase = matchCase
        End If
    End With
    lastStart = -1
    Do While f.Find.Execute
        ' 1.33.1 (WF2): only forward, and only inside the story. Word's Find can go back to an earlier match (text in a
        ' field or a content control) or run past a short range; either made a search run until the limit.
        If f.Start <= lastStart Or f.Start < story.Start Or f.End > story.End Then Exit Do
        lastStart = f.Start
        c.Add f.Duplicate
        If c.Count >= limit Then Exit Do
        If f.End >= story.End Then Exit Do
        f.Collapse wdCollapseEnd
    Loop
Done:
    Set SKW_TextRanges = c
End Function

Public Function SKW_FieldTypeName(ByVal t As Long) As String
    Select Case t
        Case wdFieldRef: SKW_FieldTypeName = "REF"
        Case wdFieldPageRef: SKW_FieldTypeName = "PAGEREF"
        Case wdFieldNoteRef: SKW_FieldTypeName = "NOTEREF"
        Case wdFieldSequence: SKW_FieldTypeName = "SEQ"
        Case wdFieldStyleRef: SKW_FieldTypeName = "STYLEREF"
        Case wdFieldTOC: SKW_FieldTypeName = "TOC"
        Case wdFieldTOCEntry: SKW_FieldTypeName = "TC"
        Case wdFieldPage: SKW_FieldTypeName = "PAGE"
        Case wdFieldNumPages: SKW_FieldTypeName = "NUMPAGES"
        Case wdFieldSectionPages: SKW_FieldTypeName = "SECTIONPAGES"
        Case wdFieldHyperlink: SKW_FieldTypeName = "HYPERLINK"
        Case wdFieldLink: SKW_FieldTypeName = "LINK"
        Case wdFieldIncludeText: SKW_FieldTypeName = "INCLUDETEXT"
        Case wdFieldIncludePicture: SKW_FieldTypeName = "INCLUDEPICTURE"
        Case wdFieldDocProperty: SKW_FieldTypeName = "DOCPROPERTY"
        Case wdFieldDate: SKW_FieldTypeName = "DATE"
        Case wdFieldMergeField: SKW_FieldTypeName = "MERGEFIELD"
        Case wdFieldAutoTextList: SKW_FieldTypeName = "AUTOTEXTLIST"
        Case wdFieldEmpty: SKW_FieldTypeName = "(empty)"
        Case Else: SKW_FieldTypeName = "Type " & t
    End Select
End Function

' The bookmark a REF, PAGEREF or NOTEREF field points to.
Public Function SKW_FieldBookmark(ByVal f As Object) As String
    Dim c As String, parts As Variant, i As Long
    c = Trim$(f.Code.Text)
    parts = Split(c, " ")
    For i = 1 To UBound(parts)
        If Len(parts(i)) > 0 Then SKW_FieldBookmark = Replace(parts(i), """", ""): Exit Function
    Next
End Function

' ---------------------------------------------------------------------
' 1.55.0 (with Stationkeeper 4.290.0; his words 2026-12-21 "I want first letter capitalized titles and button text",
' his card 2026-12-22 "Chicago: small words lower"): a button's or tab's words in title case, Chicago's (8.159 to
' 8.162) as the app's: first and last words and a word after a colon capitalized; articles, and, but, for, or, nor
' and short prepositions lower case; each part of a hyphenated word capitalized. It only raises first letters: a
' capital is never lowered, and a word with a capital inside, a numeral, or . _ / \ @ in it (an acronym, a file name,
' a version) or in quotation marks is kept as written. Check box text and messages stay as sentences.
' ---------------------------------------------------------------------
Public Function SKW_Title(ByVal s As String) As String
    Dim w() As String, i As Long, lastW As Long, first As Boolean, e As String
    If Len(s) = 0 Then SKW_Title = s: Exit Function
    w = Split(s, " ")
    lastW = -1
    For i = UBound(w) To 0 Step -1
        If SKW_TitleLetters(w(i)) Then lastW = i: Exit For
    Next
    first = True
    For i = 0 To UBound(w)
        If SKW_TitleLetters(w(i)) Then
            w(i) = SKW_TitleWord(w(i), first, i = lastW)
            e = Right$(w(i), 1)
            first = (e = ":" Or e = "?" Or e = "!")
        ElseIf w(i) = "-" Or w(i) = ChrW$(8212) Or w(i) = ChrW$(8211) Then
            first = True
        ElseIf Len(w(i)) > 0 Then
            e = Right$(w(i), 1)
            If e = ":" Or e = "?" Or e = "!" Then
                first = True
            ElseIf w(i) Like "*#*" Then
                first = False                                   ' "1 of 1": a number ends a colon's reach
            End If
        End If
    Next
    SKW_Title = Join(w, " ")
End Function

Private Function SKW_TitleLetters(ByVal t As String) As Boolean
    Dim i As Long, c As String
    For i = 1 To Len(t)
        c = Mid$(t, i, 1)
        If LCase$(c) <> UCase$(c) Then SKW_TitleLetters = True: Exit Function
    Next
End Function

Private Function SKW_TitleWord(ByVal t As String, ByVal first As Boolean, ByVal last As Boolean) As String
    Const SMALL As String = " a an the and but for or nor as at by in of off on to up via per from into onto over upon with down near past like than vs vs. "
    Dim a As Long, b As Long, c As String, lead As String, core As String, trail As String, bare As String
    Dim p() As String, k As Long, isSmall As Boolean, q As String, i As Long
    SKW_TitleWord = t
    a = 1
    Do While a <= Len(t)
        c = Mid$(t, a, 1)
        If LCase$(c) <> UCase$(c) Then Exit Do
        a = a + 1
    Loop
    b = Len(t)
    Do While b >= a
        c = Mid$(t, b, 1)
        If LCase$(c) <> UCase$(c) Then Exit Do
        b = b - 1
    Loop
    If b < a Then Exit Function
    lead = Left$(t, a - 1): core = Mid$(t, a, b - a + 1): trail = Mid$(t, b + 1)
    If InStr(lead, """") > 0 Or InStr(lead, "'") > 0 Or InStr(lead, ChrW$(8220)) > 0 Or InStr(lead, ChrW$(8216)) > 0 Then Exit Function
    bare = t
    Do While Len(bare) > 0 And InStr("([{+", Left$(bare, 1)) > 0
        bare = Mid$(bare, 2)
    Loop
    Do While Len(bare) > 0 And InStr(".,:;!?)]}" & ChrW$(8230), Right$(bare, 1)) > 0
        bare = Left$(bare, Len(bare) - 1)
    Loop
    bare = Replace(Replace(Replace(bare, "'", ""), ChrW$(8217), ""), "-", "")
    For i = 1 To Len(bare)
        c = Mid$(bare, i, 1)
        If c Like "#" Or InStr("._/\@#$%=<>{}[]|~`", c) > 0 Then Exit Function
        If i > 1 And c <> LCase$(c) Then Exit Function
    Next
    p = Split(core, "-")
    For k = 0 To UBound(p)
        If Len(p(k)) > 0 Then
            c = Left$(p(k), 1)
            If c <> UCase$(c) Then
                q = LCase$(p(k))
                If Right$(q, 1) = "'" Or Right$(q, 1) = ChrW$(8217) Then q = Left$(q, Len(q) - 1)
                isSmall = InStr(SMALL, " " & q & " ") > 0
                If Not (k > 0 And isSmall) Then
                    If Not isSmall Or (first And k = 0) Or (last And k = UBound(p)) Then p(k) = UCase$(c) & Mid$(p(k), 2)
                End If
            End If
        End If
    Next
    SKW_TitleWord = lead & Join(p, "-") & trail
End Function
