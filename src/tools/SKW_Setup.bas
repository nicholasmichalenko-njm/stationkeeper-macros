Attribute VB_Name = "SKW_Setup"
' =====================================================================
' Stationkeeper Tools: setup.
'   MakeStandardsWorkbook     makes a Global Standards workbook in Excel to fill in
'   ChooseStandardsWorkbook   points the tools at the Global Standards workbook
'   ChooseEffortStandardsWorkbook   lays an effort's own standards over the Global Standards
' SKW_ToolList gives the Stationkeeper Macros menu the title, category and
' description of every tool, so they show up described in the menu.
' =====================================================================
Option Explicit

' Makes a new standards workbook (allowed styles, table types, placeholders, settings and more) with sensible starting values, opens it in Excel to fill in, and points the tools at it.
Public Sub MakeStandardsWorkbook()
    Dim p As String, sug As String
    If SKW_IsQuiet() Then Exit Sub   ' needs a person to choose where
    sug = ThisDocument.Path & "\" & SKW_Stem(ThisDocument.Name) & " standards.xlsx"
    With Application.FileDialog(2)
        .Title = "Where should the standards workbook go?"
        .InitialFileName = sug
        If .Show <> -1 Then Exit Sub
        p = .SelectedItems(1)
    End With
    If LCase$(Right$(p, 5)) <> ".xlsx" Then p = SKW_Stem(p) & ".xlsx"
    If Len(Dir$(p)) > 0 Then
        If MsgBox(Mid$(p, InStrRev(p, "\") + 1) & " already exists. Replace it?", vbYesNo + vbQuestion, SKW_APP) <> vbYes Then Exit Sub
    End If
    SKW_Say SKW_MakeStandardsWorkbook(p, True)
End Sub

' Points the tools at the Global Standards workbook (allowed styles, table types, placeholders and settings). Each person chooses it once per template.
Public Sub ChooseStandardsWorkbook()
    Dim p As String
    If SKW_IsQuiet() Then Exit Sub   ' needs a person to choose the file
    With Application.FileDialog(3)
        .Title = "Choose the Global Standards workbook"
        .Filters.Clear
        .Filters.Add "Excel workbooks", "*.xlsx;*.xlsm;*.xls"
        .AllowMultiSelect = False
        If Len(SKW_StandardsPath()) > 0 Then .InitialFileName = SKW_StandardsPath()
        If .Show <> -1 Then Exit Sub
        p = .SelectedItems(1)
    End With
    SKW_Say SKW_ChooseStandards(p)
End Sub

' Chooses the folder where reports are saved, on this PC. Each report is saved there as it is made, named for the report, the file it checked and the time. With no folder chosen, reports open and are not saved.
Public Sub ChooseReportsFolder()
    Dim cur As String, a As VbMsgBoxResult, p As String
    If SKW_IsQuiet() Then Exit Sub   ' needs a person to choose the folder
    cur = SKW_ReportsFolder()
    If Len(cur) > 0 Then
        a = MsgBox("Reports are saved in:" & vbCr & cur & vbCr & vbCr & "Choose another folder?" & vbCr & _
                   "No stops saving them: reports then open and are yours to save or close.", vbYesNoCancel + vbQuestion, SKW_APP)
        If a = vbCancel Then Exit Sub
        If a = vbNo Then
            SKW_SetReportsFolder ""
            SKW_Say "Reports are no longer saved. They open, and you save the ones you want."
            Exit Sub
        End If
    End If
    With Application.FileDialog(4)
        .Title = "Choose where Stationkeeper reports are saved"
        If Len(cur) > 0 Then .InitialFileName = cur & "\"
        If .Show <> -1 Then Exit Sub
        p = .SelectedItems(1)
    End With
    SKW_SetReportsFolder p
    SKW_Say "Reports are saved in " & p & "."
End Sub

' ---------------------------------------------------------------------
Public Function SKW_ChooseStandards(ByVal p As String) As String
    Dim found As Boolean, was As String, said As String
    ' A workbook in OneDrive or SharePoint comes back from the picker as a web address: use its copy on this PC.
    p = SKW_LocalPath(p)
    If LCase$(Left$(p, 4)) = "http" Then
        SKW_ChooseStandards = "That workbook is kept in OneDrive or SharePoint, and its copy on this PC was not found in a synced folder. " & _
            "Nothing was changed. Make sure the folder is synced to this PC (it shows in File Explorer), then choose the workbook again. " & _
            "Or keep a copy of the workbook in a folder on this PC and choose that." & vbCr & vbCr & "The address Word gave: " & p
        Exit Function
    End If
    On Error Resume Next
    found = (Len(Dir$(p)) > 0)
    On Error GoTo 0
    If Not found Then SKW_ChooseStandards = "Not found: " & p & vbCr & "Nothing was changed.": Exit Function
    was = SKW_StandardsPath()
    SKW_SetStandardsPath p
    If SKW_Workbook() Is Nothing Then
        ' The workbook the tools had before stays in use.
        SKW_SetStandardsPath was
        SKW_ChooseStandards = "That workbook could not be read" & IIf(Len(SKW_StdError) > 0, " (" & SKW_StdError & ")", "") & _
            ". Nothing was changed." & vbCr & "If it is open in Excel with a cell being typed in, press Enter there and choose it again."
        Exit Function
    End If
    ' A workbook that says it is an effort's or a program's is not the Global Standards (1.22.0).
    If SKW_StdKind() = "Effort Standards" Or SKW_StdKind() = "Program Standards" Then
        said = SKW_StdKind()
        SKW_SetStandardsPath was
        SKW_ChooseStandards = "That workbook says it is " & IIf(said = "Effort Standards", "an Effort Standards", "a Program Standards") & " workbook (the line ""This workbook is"" on its Read me tab). " & _
            "Nothing was changed." & vbCr & "Choose it as this effort's standards instead: it is laid over the Global Standards."
        Exit Function
    End If
    SKW_ChooseStandards = "The tools now use " & Mid$(p, InStrRev(p, "\") + 1) & " for " & ThisDocument.Name & "." & vbCr & vbCr & _
        SKW_StandardsSummary() & vbCr & vbCr & IIf(SKW_StdKind() = "Global Standards", "Its Read me tab says it is the Global Standards.", _
        "It does not say what it is yet (no line ""This workbook is"" on a Read me tab). It is read as before. Check This Workbook says more.")
End Function

' Chooses the effort's own standards workbook, laid over the Global Standards. p "" clears it.
Public Function SKW_ChooseEffortStandards(ByVal p As String) As String
    Dim found As Boolean, was As String, note As String, kindWord As String
    If Len(Trim$(p)) = 0 Then
        SKW_SetEffortStdPath ""
        On Error Resume Next
        DeleteSetting SKW_APP, "EffortKind", ThisDocument.Name
        On Error GoTo 0
        SKW_ChooseEffortStandards = "No effort's workbook is pointed to now. The tools look for one in the folder of the document in front and the folders above it; with none there, the Global Standards stand alone."
        Exit Function
    End If
    If SKW_Workbook() Is Nothing Then
        SKW_ChooseEffortStandards = "Choose the Global Standards workbook first. An effort's workbook holds only what the effort changes; the rest comes from the Global Standards. Nothing was changed."
        Exit Function
    End If
    p = SKW_LocalPath(p)
    If LCase$(Left$(p, 4)) = "http" Then
        SKW_ChooseEffortStandards = "That workbook is kept in OneDrive or SharePoint, and its copy on this PC was not found in a synced folder. Nothing was changed." & vbCr & vbCr & "The address Word gave: " & p
        Exit Function
    End If
    On Error Resume Next
    found = (Len(Dir$(p)) > 0)
    On Error GoTo 0
    If Not found Then SKW_ChooseEffortStandards = "Not found: " & p & vbCr & "Nothing was changed.": Exit Function
    If LCase$(p) = LCase$(SKW_StandardsPath()) Then SKW_ChooseEffortStandards = "That is the Global Standards workbook itself. Nothing was changed.": Exit Function
    was = SKW_EffortStdPath()
    SKW_SetEffortStdPath p
    note = SKW_EffortStdNote()
    If InStr(note, "stand alone") > 0 Or Len(note) = 0 Then
        SKW_SetEffortStdPath was
        SKW_ChooseEffortStandards = "That workbook could not be read as an effort's standards. Nothing was changed." & vbCr & _
            "If it is open in Excel with a cell being typed in, press Enter there and choose it again."
        Exit Function
    End If
    ' A workbook that says it is the Global Standards is not an effort's (1.22.0).
    If SKW_EffKind() = "Global Standards" Then
        SKW_SetEffortStdPath was
        SKW_ChooseEffortStandards = "That workbook says it is a Global Standards workbook (the line ""This workbook is"" on its Read me tab). Nothing was changed." & vbCr & _
            "An effort's workbook says Effort Standards there, and a program's says Program Standards."
        Exit Function
    End If
    ' The menu's line says effort or program by what the workbook says, or by its file name for an older one.
    kindWord = IIf(SKW_EffKind() = "Program Standards" Or (Len(SKW_EffKind()) = 0 And SKW_KindFromName(p) = "Program Standards"), "program", "effort")
    SaveSetting SKW_APP, "EffortKind", ThisDocument.Name, kindWord
    SKW_ChooseEffortStandards = "The tools now lay " & Mid$(p, InStrRev(p, "\") + 1) & " over the Global Standards for " & ThisDocument.Name & ": " & note & "." & vbCr & vbCr & _
        "Where the " & kindWord & " sets a value it wins. A blank cell keeps the Global Standards' value. Every report names both workbooks." & _
        IIf(Len(SKW_EffKind()) > 0, vbCr & vbCr & "Its Read me tab says it is " & IIf(kindWord = "program", "a Program Standards", "an Effort Standards") & " workbook" & _
            IIf(Len(SKW_EffOwner()) > 0, " and that it belongs to " & SKW_EffOwner(), "") & ".", "")
End Function

Public Sub ChooseEffortStandardsWorkbook()
    Dim p As String
    If SKW_IsQuiet() Then Exit Sub   ' needs a person to choose the file
    With Application.FileDialog(3)
        .Title = "Choose the effort's or the program's standards workbook"
        .Filters.Clear
        .Filters.Add "Excel workbooks", "*.xlsx;*.xlsm;*.xls"
        .AllowMultiSelect = False
        If Len(SKW_EffortStdPath()) > 0 Then .InitialFileName = SKW_EffortStdPath()
        If .Show <> -1 Then Exit Sub
        p = .SelectedItems(1)
    End With
    SKW_Say SKW_ChooseEffortStandards(p)
End Sub

Public Function SKW_StandardsSummary() As String
    Dim s As String, v As Variant
    ' The Stationkeeper app's Global Standards workbook is named by its own sheets.
    If SKW_WbRows("Table looks").Count > 0 Or SKW_WbRows("Captions").Count > 0 Then
        For Each v In Array("Table looks", "Table types", "Captions", "Styles", "Settings")
            s = s & v & ": " & SKW_WbRows(CStr(v)).Count & IIf(v = "Settings", "", ", ")
        Next
        SKW_StandardsSummary = "It is a Global Standards workbook from the Stationkeeper app. Rows read: " & s
        Exit Function
    End If
    For Each v In Array("Allowed styles", "Table types", "Placeholders", "Banned phrases", "Fonts", "Acronyms", "Style map", "Page limits", "Settings")
        s = s & v & ": " & SKW_Rows(CStr(v)).Count & IIf(v = "Settings", "", ", ")
    Next
    SKW_StandardsSummary = s
End Function

' Writes the starter workbook. openAfter leaves it open in Excel to fill in.
Public Function SKW_MakeStandardsWorkbook(ByVal p As String, ByVal openAfter As Boolean) As String
    Dim xl As Object, wb As Object, ed As String
    On Error GoTo Fail
    SKW_Status "Making the standards workbook..."
    Set xl = CreateObject("Excel.Application")
    xl.DisplayAlerts = False
    Set wb = xl.Workbooks.Add
    Do While wb.Worksheets.Count > 1
        wb.Worksheets(wb.Worksheets.Count).Delete
    Loop
    Sheet wb, 1, "Read me", Array( _
        Array("Stationkeeper Tools standards workbook"), _
        Array("Each sheet is one kind of Global rule. Row 1 holds the column names: keep them as they are."), _
        Array("Add, change or remove rows below row 1. Blank rows are ignored."), _
        Array("Yes/No columns accept Yes or No."), _
        Array("In Word, run ChooseStandardsWorkbook once to point the tools at this file. The tools read it again whenever it changes."), _
        Array("Made " & Format$(Now, "yyyy-mm-dd") & " for " & ThisDocument.Name & " by Stationkeeper Tools " & SKW_VERSION & "."))
    Dim moreSettings As Variant   ' a second list: one statement allows only 24 line continuations
    moreSettings = Array( _
        Array("DeckFooterText", "", "The footer every slide shows, such as Proprietary - Company Name (Deck Marking Check and Fix)."), _
        Array("DeckMarking", "", "A marking every slide must show somewhere, such as CUI or Proprietary (Deck Marking Check and Fix)."), _
        Array("DeckLanguage", "en-US", "The proofing language for slide text: en-US, en-GB or a number such as 1033 (Deck Language Check and Fix)."), _
        Array("DeckTableStyle", "", "The Global table style: an id such as {5C22544A-7EE6-4342-B048-85BDC9FD1C3A}, or the name of a style a table in the deck uses (Deck Table Style Check and Fix)."), _
        Array("DeckExtraColors", "", "Colors allowed besides the theme's, such as #003366; #C00000 (Deck Color Check)."), _
        Array("DeliveryCheckSkip", "", "Checks the Delivery Checks leave out, by their name in the report, such as Colors; Typography; Merged cells."))
    Sheet wb, 2, "Settings", JoinRows(Array( _
        Array("Setting", "Value", "What it does"), _
        Array("StylePrefix", "", "Styles whose names start with this (for example AA) count as Global styles and are allowed."), _
        Array("CaptionStyle", "Caption", "The style captions use."), _
        Array("CaptionInFirstRow", "No", "Yes if your tables carry their caption in the first row instead of above or below."), _
        Array("KeepOnClear", "Bold, Italic, Superscript, Subscript", "Emphasis that is not hand formatting: not reported and kept when clearing. Use None to clear everything."), _
        Array("CheckTablesForDirectFormatting", "Yes", "No skips table text in the Direct Formatting Report."), _
        Array("TableWidthPercent", "100", "Width of tables when no table types are listed."), _
        Array("TableCaptionPosition", "Above", "Where table captions go: Above or Below."), _
        Array("FigureCaptionPosition", "Below", "Where figure captions go: Above or Below."), _
        Array("TableLabel", "Table", "The caption label for tables (the SEQ name)."), _
        Array("FigureLabel", "Figure", "The caption label for figures (the SEQ name)."), _
        Array("MaxKeepWithNextChain", "8", "More paragraphs than this in a row set to Keep with next are reported."), _
        Array("StyleSource", "", "Full path of the Global template to bring styles in from. Blank: the document's attached template."), _
        Array("AcronymList", "", "Full path of an acronym list exported from the Stationkeeper app (Excel or CSV), read with the Acronyms sheet."), _
        Array("PageLimitTotal", "", "Page limit for the whole document. Blank: no limit."), _
        Array("BulletStyle", "List Bullet", "The Global bullet list style (Apply List Styles)."), _
        Array("NumberStyle", "List Number", "The Global numbered list style (Apply List Styles)."), _
        Array("AcronymListUsedOnly", "Yes", "Insert Acronym List: Yes lists only acronyms used in the document; No lists every meaning."), _
        Array("DeckMinFontSize", "10", "Smallest text size allowed on slides (Deck Small Text)."), _
        Array("DeckTemplate", "", "Full path of the Global PowerPoint template (.potx) that decks are checked and conformed against. Blank: the master most slides use."), _
        Array("DeckFirstSlideNumber", "1", "The number the first slide carries (Deck Slide Number Check and Fix)."), _
        Array("DeckNumberTitleSlide", "No", "Yes: title slides show a number too. No: they do not.")), moreSettings)
    Sheet wb, 3, "Allowed styles", Array( _
        Array("Style", "Required", "Notes"), _
        Array("Normal", "", ""), Array("Heading 1", "Yes", ""), Array("Heading 2", "", ""), Array("Heading 3", "", ""), _
        Array("Heading 4", "", ""), Array("Title", "", ""), Array("Subtitle", "", ""), Array("Caption", "", ""), _
        Array("List Bullet", "", ""), Array("List Bullet 2", "", ""), Array("List Number", "", ""), Array("List Number 2", "", ""), _
        Array("List Paragraph", "", ""), Array("Quote", "", ""), Array("No Spacing", "", ""), _
        Array("TOC Heading", "", ""), Array("TOC 1", "", ""), Array("TOC 2", "", ""), Array("TOC 3", "", ""), _
        Array("Table of Figures", "", ""), Array("Header", "", ""), Array("Footer", "", ""), Array("Footnote Text", "", ""), _
        Array("Endnote Text", "", ""))
    Sheet wb, 4, "Table types", Array( _
        Array("Type", "Header row repeats", "Rows may break across pages", "Width percent", _
              "Header row style", "Body style", "Notes row style", "Has notes row", "Cell padding", _
              "Cell margins", "Border style", "Border width", "Border color"), _
        Array("Standard", "Yes", "No", "100", "", "", "", "No", "", "", "", "", ""), _
        Array("Compact", "Yes", "No", "100", "", "", "", "No", "2", "", "", "", ""))
    Sheet wb, 5, "Placeholders", Array( _
        Array("Text", "Notes"), Array("TBD", ""), Array("TBR", ""), Array("TBS", ""), Array("XXX", ""), _
        Array("[insert", "Matches [insert ...] and [Insert ...]"), Array("Lorem ipsum", ""), Array("<<", ""), Array(">>", ""), _
        Array("???", ""), Array("Click or tap here to enter text", "Empty content controls"))
    Sheet wb, 6, "Banned phrases", Array( _
        Array("Phrase", "Replacement", "Rule ID", "Reason", "Match case", "Whole word"), _
        Array("utilize", "use", "PL-01", "Plain language", "No", "Yes"), _
        Array("in order to", "to", "PL-02", "Plain language", "No", "Yes"), _
        Array("and/or", "", "PL-03", "Say which you mean", "No", "No"))
    Sheet wb, 7, "Fonts", Array(Array("Font", "Allowed", "Notes"), Array("Calibri", "Yes", ""), Array("Calibri Light", "Yes", ""), _
        Array("Cambria Math", "Yes", "Equations"), Array("Symbol", "Yes", ""))
    Sheet wb, 8, "Acronyms", Array(Array("Acronym", "Definition"), Array("RFP", "Request for Proposal"))
    Sheet wb, 9, "Ignore", Array(Array("Text", "Why"), Array("", ""))
    Sheet wb, 10, "Dictionaries", Array(Array("Path", "Notes"), Array("", "Full path to a Global custom dictionary (.dic)"))
    Sheet wb, 11, "Style map", Array(Array("From", "To", "Notes"), Array("", "", "Remap Style changes every use of From to To (for example an old style to the Global style)"))
    Sheet wb, 12, "Page limits", Array(Array("Heading", "Max pages", "Notes"), Array("", "", "A top-level heading (or how it starts, for example Volume I) and its page limit"))
    wb.Worksheets(1).Activate
    wb.SaveAs p, 51
    If openAfter And Not SKW_IsQuiet() Then
        xl.Visible = True
        xl.DisplayAlerts = True
        xl.UserControl = True
    Else
        wb.Close False
        xl.Quit
    End If
    SKW_SetStandardsPath p
    SKW_Status ""
    SKW_MakeStandardsWorkbook = "Made " & Mid$(p, InStrRev(p, "\") + 1) & " and pointed the tools at it." & vbCr & vbCr & _
        "Fill in the Global styles, table types and placeholders, save it, and the tools use it from the next run." & vbCr & _
        "Share the file with your team: each person runs ChooseStandardsWorkbook once."
    Exit Function
Fail:
    ed = Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    If Not xl Is Nothing Then xl.Quit
    SKW_MakeStandardsWorkbook = "The workbook could not be made: " & ed
End Function

Private Function JoinRows(ByVal a As Variant, ByVal b As Variant) As Variant
    Dim v() As Variant, i As Long, n As Long
    ReDim v(0 To UBound(a) + UBound(b) + 1)
    For i = 0 To UBound(a): v(i) = a(i): Next
    n = UBound(a) + 1
    For i = 0 To UBound(b): v(n + i) = b(i): Next
    JoinRows = v
End Function

Private Sub Sheet(ByVal wb As Object, ByVal idx As Long, ByVal nm As String, ByVal rows As Variant)
    Dim ws As Object, r As Long, c As Long, nC As Long, v() As Variant
    If wb.Worksheets.Count < idx Then wb.Worksheets.Add After:=wb.Worksheets(wb.Worksheets.Count)
    Set ws = wb.Worksheets(idx)
    ws.Name = nm
    For r = 0 To UBound(rows)
        If UBound(rows(r)) + 1 > nC Then nC = UBound(rows(r)) + 1
    Next
    ReDim v(1 To UBound(rows) + 1, 1 To nC)
    For r = 0 To UBound(rows)
        For c = 0 To UBound(rows(r))
            v(r + 1, c + 1) = rows(r)(c)
        Next
    Next
    ws.Range(ws.Cells(1, 1), ws.Cells(UBound(rows) + 1, nC)).NumberFormat = "@"
    ws.Range(ws.Cells(1, 1), ws.Cells(UBound(rows) + 1, nC)).Value = v
    If nm <> "Read me" Then
        ws.Rows(1).Font.Bold = True
        ws.Rows(1).Interior.Color = RGB(221, 235, 247)
        ws.Activate
        ws.Parent.Windows(1).FreezePanes = False
        ws.Range("A2").Select
        ws.Parent.Windows(1).FreezePanes = True
    Else
        ws.Range("A1").Font.Bold = True
        ws.Range("A1").Font.Size = 14
    End If
    ws.Columns.AutoFit
    For c = 1 To nC
        If ws.Columns(c).ColumnWidth > 60 Then ws.Columns(c).ColumnWidth = 60
    Next
End Sub

' ---------------------------------------------------------------------
' The menu entries for every tool (JSON, read by Stationkeeper Macros).
' ---------------------------------------------------------------------
Public Function SKW_ToolList() As String
    Dim s As String
    s = "{""macros"": ["
    s = s & T("SKW_Setup.MakeStandardsWorkbook", "Make Standards Workbook", "Tools setup", _
        "Makes a new Global Standards workbook in Excel (allowed styles, table types, placeholders, settings) with starting values, opens it to fill in, and points the tools at it.", _
        "standards, excel, setup, rules", "Template", "Template", "No, it only reports")
    s = s & "," & T("SKW_Setup.ChooseStandardsWorkbook", "Choose Standards Workbook", "Tools setup", _
        "Points the tools at the Global Standards workbook. Each person does this once per template.", _
        "standards, excel, setup, rules", "Template", "Template", "No, it only reports")
    s = s & "," & T("SKW_Setup.ChooseEffortStandardsWorkbook", "Choose Effort Standards Workbook", "Tools setup", _
        "Lays an effort's or a program's own standards workbook (Effort Standards or Program Standards; the app's older Effort Formatting file too) over the Global Standards. Where it sets a value it wins; a blank keeps the Global value. A workbook that says it is the Global Standards is refused. With none pointed to, the tools use the one found in the folder of the document in front or up to three folders above it. The menu's standards lines do the same.", _
        "standards, effort, program, excel, setup, rules, effort standards, program standards, effort formatting", "Template", "Template", "No, it only reports")
    s = s & "," & T("SKW_Workbooks.CheckThisWorkbook", "Check This Workbook", "Tools setup", _
        "Asks for a standards workbook and says what is wrong with it in plain words: what it says it is on its Read me tab, each tab the tools know and each tab of your own, a first row without column names, a missing Name column, blank and repeated Names, a Status that is not Approved, Draft or Retired, and merged cells in a list. It names the tab, the row and the reason. The workbook is only read.", _
        "standards, workbook, excel, check, read me, tabs, columns, names, status", "Template", "Template", "No, it only reports")
    s = s & "," & T("SKW_Workbooks.NewWorkbook", "New Workbook", "Tools setup", _
        "Makes a new, blank standards workbook: the Global Standards, one effort's Effort Standards or one program's Program Standards. It has a Read me tab that says what it is, and every tab with all its columns and no rows, under the plain column names. It asks for the kind, the name and the folder, and never writes over a file. Stationkeeper 4.57.0 or later reads the plain names; an older Stationkeeper misreads them.", _
        "standards, workbook, excel, new, blank, make, effort standards, program standards, global standards, read me, tabs, columns", "Template", "Template", "No: it makes a new file and changes no document")
    s = s & "," & T("SKW_Workbooks.AddReadMeTab", "Add a Read Me Tab", "Tools setup", _
        "Adds a Read me tab to a standards workbook that has none, as its first tab, so the workbook says what it is: Global Standards, Effort Standards or Program Standards, and who it belongs to. Nothing else in the workbook is changed. A workbook that already says what it is is left alone. Close the workbook in Excel first.", _
        "standards, workbook, excel, read me, this workbook is, it belongs to, kind, older workbook", "Template", "Template", "No: it changes the workbook, not a document")
    s = s & "," & T("SKW_Capture.CaptureStyles", "Capture Styles", "Standards", _
        "For Stationkeeper Admins. Keeps the document's styles that the effort lacks, for this effort only: the Stationkeeper app puts them on the effort's styles, in use at once and marked Added from Macro. Reports first; writes only on a yes. A style already there is never changed. No Global list is changed.", _
        "standards, styles, capture, effort, added from macro", "Styles", "Whole document", "No, it keeps them for the effort on a yes")
    s = s & "," & T("SKW_Capture.CaptureBannedPhrase", "Capture Banned Phrase", "Standards", _
        "For Stationkeeper Admins. Keeps the selected words, or a phrase you type, for this effort's Words to avoid and fix, as Banned or Avoid, with what to use instead and why: in use at once, marked Added from Macro. A phrase already there is left as it is. No Global list is changed.", _
        "standards, banned phrases, phrases, words to avoid, capture, effort, added from macro", "Text", "Selection", "No, it keeps it for the effort")
    s = s & "," & T("SKW_Capture.CaptureHeadingNumbering", "Capture Heading Numbering", "Standards", _
        "For Stationkeeper Admins. Compares the document's heading numbering (Heading 1 to 9) with the heading numbering in use, then keeps the document's numbering for this effort on a yes: in use at once, marked Added from Macro. No Global list is changed.", _
        "standards, heading numbering, section numbering, capture, effort, added from macro", "Lists, Pages and sections", "Whole document", "No, it keeps it for the effort on a yes")
    s = s & "," & T("SKW_Setup.ChooseReportsFolder", "Choose Reports Folder", "Tools setup", _
        "Chooses the folder on this PC where every report is saved as it is made, named for the report, the file it checked and the time. With no folder chosen, reports open and are not saved.", _
        "reports, folder, save, where, setup", "Template", "Template", "No, it only reports")
    s = s & "," & T("SKW_Fields.FindBrokenReferences", "Find Broken References", "Cross-references", _
        "Report of cross-references to bookmarks that are gone, fields showing Error!, internal links that go nowhere and included files that are missing. Changes nothing.", _
        "broken, error, reference not found, bookmark, links, check", "Cross-references, Fields", "Whole document", "No, it only reports")
    s = s & "," & T("SKW_Fields.FieldCodeReport", "Field Code Report", "Field Codes", _
        "Report of every field with its type, code, result and page. Changes nothing.", _
        "fields, codes, inventory, list", "Fields", "Whole document", "No, it only reports")
    s = s & "," & T("SKW_Review.PreDeliveryLeftovers", "Pre-Delivery Leftovers", "Before delivery", _
        "Report of what should not go out: comments, tracked changes, hidden text, highlighting, placeholders (TBD, XXX, [insert), author details and Stationkeeper's hidden tags in the file. Changes nothing.", _
        "final, delivery, comments, track changes, hidden, highlight, tbd, placeholder, metadata", "Comments and tracking, Hidden text, Text", "Whole document", "No, it only reports")
    s = s & "," & T("SKW_Styles.StyleInspector", "Style Inspector", "Styles", _
        "Shows the paragraph and character style at the cursor and any formatting applied by hand on top. With several paragraphs selected, makes a report. Changes nothing.", _
        "style, inspect, formatting, what style", "Styles", "Cursor position", "No, it only reports")
    s = s & "," & T("SKW_Styles.NonAllowedStyleReport", "Styles and Fonts Check", "Styles", _
        "One report of what is off the Global lists: styles used that are not allowed, required styles not used, and every font used with the ones not on the Fonts sheet flagged. Changes nothing.", _
        "styles, fonts, allowed, approved, typeface, audit, required", "Styles", "Whole document", "No, it only reports")
    s = s & "," & T("SKW_Styles.DirectFormattingReport", "Direct Formatting Report", "Styles", _
        "Report of paragraphs whose font or spacing was set by hand instead of by style. Bold, italic, superscript and subscript count as normal emphasis. Changes nothing.", _
        "direct formatting, manual formatting, font, spacing", "Styles, Text", "Whole document", "No, it only reports")
    s = s & "," & T("SKW_Styles.ClearDirectFormattingSelection", "Clear Direct Formatting (Selection)", "Styles", _
        "Clears formatting applied by hand in the selected text so it matches its style again. Keeps bold, italic, superscript and subscript, and list numbering. One Ctrl+Z undoes it.", _
        "clear, reset, direct formatting, ctrl+space, ctrl+q", "Styles, Text", "Selection", "Yes")
    s = s & "," & T("SKW_Tables.TableStandardsAudit", "Table Standards Audit", "Tables", _
        "Report of tables that do not follow the Global table types: repeating header row, rows breaking across pages, width, floating or nested tables, cell styles and captions. It asks for the most characters a cell may hold; leave it blank to skip that. Changes nothing.", _
        "tables, audit, header row, width, caption, check", "Tables, Captions", "Whole document", "No, it only reports")
    s = s & "," & T("SKW_Layout.SectionMap", "Section Map", "Layout", _
        "Report of every section: first page, orientation, paper, margins, columns, how it starts, whether headers and footers follow the previous section, and page number restarts. Changes nothing.", _
        "sections, landscape, margins, headers, footers, page numbers, link to previous", "Pages and sections, Headers and footers", "Whole document", "No, it only reports")
    s = s & "," & T("SKW_Headers.HeaderFooterMap", "Header and Footer Map", "Layout", _
        "Report of every section's page size and orientation, what its header and footer hold, which follow the section before, and where page numbers restart. Changes nothing.", _
        "headers, footers, sections, page size, landscape, orientation, link to previous, map", "Headers and footers, Pages and sections", "Whole document", "No, it only reports")
    s = s & "," & T("SKW_Headers.ReplaceHeadersByPageSize", "Replace Headers and Footers (by Page Size)", "Layout", _
        "Gives every section of one page size and orientation the same header and footer: the ones of the section at the cursor, or a Quick Part. Reports first, then works on a copy. No section break or page number setting is changed, and the page count is compared before and after.", _
        "headers, footers, sections, page size, landscape, orientation, replace, quick part, pagination", "Headers and footers, Pages and sections", "Whole document", "No, it reports; the fix works on a copy")
    s = s & "," & T("SKW_HFShapes.RemoveHeaderFooterShapes", "Remove Shapes from Headers and Footers", "Layout", _
        "Lists the shapes in the headers and footers in five groups (Pictures, Watermarks, Text boxes, Drawn shapes and lines, Charts and objects), each opening to its shapes with Show, for the whole document or this section. Tick and press Remove: they go from the open document. Shapes holding a page number stay unless ticked. One Ctrl+Z puts them all back.", _
        "headers, footers, shapes, pictures, logo, watermark, text box, wordart, remove, delete", "Headers and footers, Figures", "Whole document or this section", "Yes; one Undo puts it back")
    s = s & "," & T("SKW_Headers.PageNumberChapters", "Page Numbers: Chapter Numbers On or Off", "Layout", _
        "Sets every section's page numbers to include the chapter number (1-3) or to leave it out (3), in one action. The heading level and separator start from the Global Standards' Captions sheet. Reports first, then works on a copy. Restart, start at and number format are not changed.", _
        "page numbers, chapter, chapter number, sections, footers, separator, heading level, pagination", "Pages and sections, Headers and footers", "Whole document", "No, it reports; the fix works on a copy")
    s = s & "," & T("SKW_Headers.PageNumberRestart", "Page Numbers: Restart at Each Chapter or Continue", "Layout", _
        "Sets page numbers to start at 1 at each chapter, or to continue through the whole document, in one action. A chapter starts where a section opens with the chapter heading; sections inside a chapter continue. Reports first, then works on a copy. Number format and chapter numbers are not changed.", _
        "page numbers, restart, start at 1, continue, chapter, sections, pagination, numbering", "Pages and sections, Headers and footers", "Whole document", "No, it reports; the fix works on a copy")
    s = s & "," & T("SKW_Review.BannedPhrasesReview", "Banned Phrases Review", "Technical Edit", _
        "Finds the Global banned phrases in the selection or the whole body. Ones with a replacement are changed as tracked changes; every finding gets a comment naming the rule. One Ctrl+Z undoes it.", _
        "banned, phrases, plain language, words, wording, style guide, track", "Text, Comments and tracking", "Selection or whole document", "Yes")
    s = s & "," & T("SKW_Fields.StyleCrossReferences", "Style Cross-References", "Cross-references", _
        "Gives every cross-reference in the document the Global cross-reference character style, and sets each one to keep it when fields update. The style's name comes from the Global Standards (Settings: cross_reference_style). Reports first. Tables of contents and figures are left alone. One Ctrl+Z undoes it.", _
        "cross-references, style, character style, ref, fields, see section", "Cross-references, Fields, Styles", "Whole document", "Yes")
    s = s & "," & T("SKW_Tables.AddTableRows", "Add Rows to Table", "Tables", _
        "Adds several empty rows to the table the cursor is in. Says how many rows the table has, asks how many more you need, and puts them at the end or below the cursor's row. The new rows take the look of the row they follow. One Ctrl+Z undoes it.", _
        "tables, rows, add rows, insert rows, more rows", "Tables", "Table at the cursor", "Yes")
    s = s & "," & T("SKW_Tables.TableRolesCheck", "Table Roles Check", "Tables", _
        "Report of every table's rows by role (caption, header, divider, total, body) and its cells by kind (number, short text, long text), with the rows to look at. Changes nothing, then offers to style every table in a copy.", _
        "tables, roles, total row, divider row, numbers, alignment, format all tables, fix", "Tables", "Whole document", "No, it reports; the fix works on a copy")
    s = s & "," & T("SKW_Tables.ApplyTableRolesHere", "Apply Table Roles (Table at Cursor)", "Tables", _
        "Styles the table at the cursor by role: caption row, header row, divider rows, total rows, number cells, short text and long text. One Ctrl+Z undoes it.", _
        "tables, roles, total row, divider row, numbers, alignment, format, fix", "Tables", "Table at the cursor", "Yes")
    s = s & "," & T("SKW_Tables.AssignTableRole", "Assign Table Role (Selected Rows)", "Tables", _
        "Sets the selected rows to a role you pick (header, subhead, body, subtotal, total, note, caption) and styles them. The table is then assigned: its rows keep their roles on every later fix. One Ctrl+Z undoes it.", _
        "tables, roles, assign, header, total, subtotal, subhead, note, row", "Tables", "Table at the cursor", "Yes")
    s = s & "," & T("SKW_Tables.ShowTableRoles", "Show Table Roles", "Tables", _
        "Shows each row's role beside it: Word's Draft view with the style area open, so every paragraph's style name sits at the left. Run it again to go back.", _
        "tables, roles, show, review, style area, draft view", "Tables", "Whole document", "No, it only changes the view")
    s = s & "," & T("SKW_Quick.QuickTableFormatHere", "Quick Table Format (Table at Cursor)", "Tables", _
        "Sets the table at the cursor from the Global Standards: the header row's style, the body rows' style and the cell margins. One Ctrl+Z undoes it.", _
        "tables, quick, global standards, header row, body, cell margins, style, format, fix", "Tables", "Table at the cursor", "Yes")
    s = s & "," & T("SKW_Quick.QuickTableFormatAll", "Quick Table Format (All Tables)", "Tables", _
        "Report of every table against the Global Standards: the header row's style, the body rows' style and the cell margins. Changes nothing, then offers to set every table in a copy.", _
        "tables, quick, global standards, header row, body, cell margins, style, format all tables, fix", "Tables", "Whole document", "No, it reports; the fix works on a copy")
    s = s & "," & T("SKW_Quick.QuickCaptionFormatHere", "Quick Caption Format (Caption at Cursor)", "Tables", _
        "Sets the caption at the cursor from the Global Standards: its paragraph style, what follows the number, the style's tab stops and indents, and the action caption's style. One Ctrl+Z undoes it.", _
        "captions, quick, action caption, style, figure, table, format, fix", "Captions, Tables, Figures", "Paragraph at the cursor", "Yes")
    s = s & "," & T("SKW_Quick.QuickCaptionFormatAll", "Quick Caption Format (All Captions)", "Tables", _
        "Report of every caption against the Global Standards' Captions sheet, each shown as title and action caption. Changes nothing, then offers to set every caption in a copy.", _
        "captions, quick, action caption, style, figure, table, format all captions, fix", "Captions, Tables, Figures", "Whole document", "No, it reports; the fix works on a copy")
    s = s & "," & T("SKW_Quick.CaptionNumberingCheck", "Caption Numbering Check", "Tables", _
        "Report of every caption's number against the Global Standards' Captions sheet: heading number then sequence, or counted straight through. Finds typed numbers, the wrong sequence name, a missing heading number and restarts. Changes nothing, then offers to repair the field codes in a copy.", _
        "captions, numbering, field codes, seq, styleref, heading number, sequential, renumber, fix", "Captions, Fields", "Whole document", "No, it reports; the fix works on a copy")
    s = s & "," & T("SKW_Quick.FixCaptionNumberHere", "Fix Caption Number (Caption at Cursor)", "Tables", _
        "Repairs the number of the caption at the cursor to follow the Global Standards' Captions sheet: its field codes, heading number, separator and restart. One Ctrl+Z undoes it.", _
        "captions, numbering, field codes, seq, styleref, heading number, fix", "Captions, Fields", "Paragraph at the cursor", "Yes")
    s = s & "," & T("SKW_Captions.CaptionAudit", "Caption Audit", "Tables", _
        "Report of tables and figures without captions, typed caption numbers, wrong labels, captions on the wrong side and repeated captions. Changes nothing.", _
        "captions, figures, tables, numbering, seq", "Captions, Tables, Figures", "Whole document", "No, it only reports")
    s = s & "," & T("SKW_Styles.ImportTeamStyles", "Import Global Styles", "Styles", _
        "Brings the Global style definitions in from the Global template (or the attached template) and lists which styles changed. One Ctrl+Z undoes it.", _
        "styles, import, update styles, template, organizer", "Styles", "Whole document", "Yes")
    s = s & "," & T("SKW_Styles.RemapStyle", "Remap Style", "Styles", _
        "A window: pick a style from the ones in the document, see each kind of paragraph in it (not in a list, bulleted or numbered by hand with its level, in a table), and pick from a list what each becomes. Bullets start on the Global Standards' list style for their level. Formatting by hand is kept, kept in part or cleared. Whole document or the selection. One Ctrl+Z undoes each Apply.", _
        "styles, replace style, remap, convert, style map, bullets, list level, direct formatting, normal", "Styles, Lists", "Whole document", "Yes")
    s = s & "," & T("SKW_Layout.KeepWithNextAudit", "Pagination Check", "Layout", _
        "One report of what moves text between pages: headings and captions that do not keep with what follows, long kept runs, manual page and column breaks, empty paragraphs used as spacing, line breaks ending paragraphs, and widows and orphans. Changes nothing.", _
        "pagination, keep with next, breaks, page break, empty paragraphs, widow, orphan, spacing", "Pages and sections, Styles", "Whole document", "No, it only reports")
    s = s & "," & T("SKW_Lists.TypedListsFinder", "Typed Lists Finder", "Technical Edit", _
        "Report of paragraphs that start with a typed bullet or number instead of a real Word list. Changes nothing.", _
        "lists, bullets, numbering, typed, manual numbers", "Lists", "Whole document", "No, it only reports")
    s = s & "," & T("SKW_Layout.TOCCheck", "TOC Check", "Field Codes", _
        "Report comparing the table of contents with the headings: headings missing, entries with no heading, page numbers out of date. Changes nothing.", _
        "toc, contents, headings, page numbers", "Fields, Pages and sections", "Whole document", "No, it only reports")
    s = s & "," & T("SKW_Acronyms.AcronymQuickCheck", "Acronym Quick Check (text only)", "Acronyms", _
        "Report of the acronyms in the typed text: uses, first use in running text, spelled out there or not, and the meaning (Acronyms sheet or the app's export). Text only: pictures are not scanned; the Stationkeeper app does the full check. Changes nothing.", _
        "acronyms, abbreviations, first use, define, spelled out", "Acronyms, Text", "Whole document", "No, it only reports")
    s = s & "," & T("SKW_Acronyms.FirstUse", "First Use", "Acronyms", _
        "A window beside the document that goes through the first-use problems the Stationkeeper app found in this volume (Acronyms > First use), in reading order. Accept makes the change now as a tracked change; Deny leaves the text as it is; Make all accepted makes the ones accepted in the app or here. The answers are one set with the app: an answer given here shows there. Nothing is saved: save the document yourself.", _
        "acronyms, first use, spell out, define, fix, apply, tracked changes, stationkeeper, apply first-use fixes", "Acronyms, Text, Comments and tracking", "Whole document", "Yes")
    s = s & "," & T("SKW_Acronyms.NotATermHere", "Not a term here", "Acronyms", _
        "On selected words: a real term that is not used as one here. This place only (it stays a find everywhere else) or This effort. The Stationkeeper app takes the answer in when Acronyms next opens. It never goes on an exclusion list. Also on the right-click.", _
        "acronyms, not a term, wrong use, this place, this effort, stationkeeper, right-click", "Acronyms", "Selection", "No, it writes to the effort's data")
    s = s & "," & T("SKW_Acronyms.AddToExclusionList", "Add to exclusion list", "Acronyms", _
        "On selected words: the scan's mistake, never a term (an ordinary word, a misread). Writes the row straight into this effort's Exclusion List, marked Added from Macro, so the Stationkeeper app does not offer it again in this effort. A shared list for every effort is changed in the app. Also on the right-click.", _
        "acronyms, exclusion list, exclude, never a term, scan mistake, stationkeeper, right-click, effort", "Acronyms", "Selection", "No, it writes to the effort's workbook")
    s = s & "," & T("SKW_Acronyms.MarkWrongForms", "Mark Wrong Forms", "Acronyms", _
        "Puts a comment on each place the document writes a form the effort's Wall of Truth says never to write (POP where the wall says PoP): Write PoP: incorrect letter case, or Write PoP: misspelling. Reads the right forms the Stationkeeper app publishes for the linked effort. Changes no text; one Ctrl+Z takes the comments off.", _
        "wall of truth, right form, wrong form, never write, letter case, misspelling, acronyms, comments, stationkeeper", "Acronyms, Comments and tracking", "Whole document", "Yes; comments only")
    s = s & "," & T("SKW_Acronyms.ShowChoicesOnPurpose", "Show Choices on Purpose", "Acronyms", _
        "Puts a comment by Stationkeeper on each place this volume writes a term its way on purpose, with the reason, so the person editing keeps it. The choices are marked in the Stationkeeper app: Acronyms, First use, On Purpose. Run it again to bring them up to date. Changes no text; one Ctrl+Z takes the comments off.", _
        "on purpose, choices, first use, acronyms, comments, keep, warn, stationkeeper", "Acronyms, Comments and tracking", "Whole document", "Yes; comments only")
    s = s & "," & T("SKW_Acronyms.TakeOutStationkeeperComments", "Take Out Stationkeeper's Comments", "Acronyms", _
        "Takes every comment by Stationkeeper out of this document before it goes out: the choices made on purpose, and the setup's references for authors. Comments by people stay, and so does one of Stationkeeper's that has a reply. Changes no text; one Ctrl+Z puts them back.", _
        "comments, delete comments, on purpose, references, submission, clean, stationkeeper", "Comments and tracking", "Whole document", "Yes; comments only")
    s = s & "," & T("SKW_Text.TypographySweep", "Typography Sweep", "Technical Edit", _
        "Report of typing slips: double spaces, spaces before punctuation, quotation marks not as Rules says, double or spaced hyphens, three dots and spaces at paragraph ends. Changes nothing.", _
        "typography, double spaces, quotes, dashes, ellipsis, typos", "Text", "Whole document", "No, it only reports")
    s = s & "," & T("SKW_TeWindow.TechnicalEdit", "Technical Edit Window", "Technical Edit", _
        "One window for the whole technical edit. A row for each kind of edit says how many were found, fixed and left: quotation marks, spaces, doubled words, dashes, numbers, capitals, headings, lists, units, words to keep together, banned phrases, cross-references. " & _
        "A row opens to its places, each with its page and Show. Tick and press Fix: words are tracked changes with a comment, marks are plain edits. By Hand lists what no macro fixes, from the Stationkeeper app's Copy Review. One Ctrl+Z puts a fix back.", _
        "technical edit, tech edit, copy edit, quotes, smart quotes, straight quotes, spaces, doubled words, serial comma, numbers, dashes, capitals, headings, lists, by hand, chicago, stationkeeper, track", "Text, Comments and tracking, Fields", "Whole document", "Yes; one Undo puts it back")
    s = s & "," & T("SKW_KeepTogether.KeepTogether", "Keep Together", "Technical Edit", _
        "A window that lists the places a line could break where it should not, in groups: numbers and units (10 kg), initials (E. B.), enumerators ((a) item), ellipses, numbered parts (Section L.4, Figure 3, Vol. II), acronyms with a space or slash, document names and the effort's keep-together words. Each group opens to its places with Show. Nothing is ticked at the start; tick and press Join: the spaces become non-breaking, as plain edits. One Ctrl+Z puts them back.", _
        "non-breaking space, keep together, line break, units, initials, section, figure, volume, chicago, technical edit", "Text", "Whole document", "Yes; one Undo puts it back")
    s = s & "," & T("SKW_TechEdit.FixCapitals", "Fix Capitals", "Technical Edit", _
        "Finds capitals mid-sentence on words that are not proper nouns, acronyms or numbered parts (Section L.4 keeps its capital; the Section does not), lists them and asks before making them lower case as tracked changes, each with a comment naming the rule. The same rule as the Stationkeeper app's Capitals check. One Ctrl+Z undoes it.", _
        "capitals, capital letters, lower case, down style, proper nouns, chicago, technical edit, track", "Text, Comments and tracking", "Whole document", "Yes")
    s = s & "," & T("SKW_TeFix.FixDashesAndNumbers", "Fix Dashes and Numbers", "Technical Edit", _
        "A window that lists, in groups, what the rules in use fix in dashes, numbers, hyphens and units: break dashes (the dash Rules says), number ranges (an en dash; from 10 to 20), e.g. and i.e. with a comma, periods and commas inside quotation marks, US or U.S. as Rules allows, prefixes closed up (nonlinear), -ly words and compounds (real-time data, data in real time), unit symbols (kHz, kg), numbers before units (5 kg) and data rates. Each group opens to its places with Show. Nothing is ticked at the start; tick and press Fix: plain edits, and one Ctrl+Z puts them back. The same rules as the Stationkeeper app's Copy Review.", _
        "dashes, em dash, en dash, ranges, numbers, prefixes, hyphens, compounds, units, us, u.s., quotation marks, chicago, technical edit", "Text", "Whole document", "Yes; one Undo puts it back")
    s = s & "," & T("SKW_TeLists.FixListPunctuation", "Fix List Punctuation", "Technical Edit", _
        "Vertical lists to the rules in use: each item starts with a capital (a tracked change with a comment), end marks as Rules says (Chicago: a period only when the items are sentences, then on every item) and a lead-in sentence ends with a colon (plain edits). Lists what it will change and asks first. One Ctrl+Z undoes it.", _
        "lists, bullets, punctuation, periods, capitals, lead-in, colon, chicago, technical edit", "Text, Comments and tracking", "Whole document", "Yes")
    s = s & "," & T("SKW_TeLists.FixHeadingCase", "Fix Heading Case", "Technical Edit", _
        "Each heading in the case Rules gives its level (Heading 1 to 3 title case and lower levels sentence case, unless Rules says otherwise), as tracked changes with a comment naming the rule. Acronyms, numbered parts and proper nouns keep their capitals; headings in capitals are left. Lists what it will change and asks first. One Ctrl+Z undoes it.", _
        "headings, heading case, title case, sentence case, capitals, chicago, technical edit, track", "Text, Comments and tracking", "Whole document", "Yes")
    s = s & "," & T("SKW_TechEdit.MakeLowerCaseHere", "Make Lower Case Here", "Technical Edit", _
        "Makes the capitalized word at the cursor, or each capitalized word in the selection, lower case as a tracked change with a comment naming the rule. One Ctrl+Z undoes it.", _
        "capitals, lower case, word, selection, chicago, technical edit, track", "Text, Comments and tracking", "Selection", "Yes")
    s = s & "," & T("SKW_TechEdit.AddAsProperNoun", "Add as a Proper Noun", "Technical Edit", _
        "Adds the word at the cursor to the effort's proper nouns, so Fix Capitals and the Stationkeeper app's Capitals check leave it alone. The app takes it in on its Style Sheet page.", _
        "proper noun, name, capitals, style sheet, stationkeeper, technical edit", "Text", "Selection", "No, it writes to the effort's data")
    s = s & "," & T("SKW_TechEdit.TechnicalEditLists", "Technical Edit Lists", "Technical Edit", _
        "Report of the lists the technical edit tools read: the style sheet's terms, known words, edit rules, keep-together words and proper nouns, each with its count and where it comes from (the linked effort, written by the Stationkeeper app's Style Sheet page, or the Global Standards workbook). Changes nothing.", _
        "style sheet, technical edit, lists, proper nouns, keep together, rules, stationkeeper", "Text", "Whole document", "No, it only reports")
    s = s & "," & T("SKW_TechEdit.RulesInUse", "Rules in Use", "Technical Edit", _
        "Report of the rules in use, writing and look, as the Stationkeeper app's Rules page keeps them: each rule's value, whether it is on, where its value came from, and which set this is (the linked effort, or the Global Standards workbook's Rules tab). Changes nothing.", _
        "rules, chicago, style, formatting, values, on, off, customer, stationkeeper, technical edit", "Text", "Whole document", "No, it only reports")
    s = s & "," & T("SKW_Fields.ApplyCrossReferenceFixes", "Apply Cross-reference Fixes", "Cross-references", _
        "Applies the cross-reference fixes accepted in the Stationkeeper app's Copy Review to this document (the draft or its edited copy): out-of-date ones updated, broken or wrong ones pointed at the target chosen in the app, and references typed by hand made into cross-references, with tracked changes on. Then a report lists each one with its page, and any it skipped with why. One Ctrl+Z undoes it.", _
        "cross-reference, broken reference, update, link, figure, table, section, copy review, stationkeeper, technical edit, track", "Fields", "Whole document", "Yes; one Undo puts it back")
    s = s & "," & T("SKW_Text.LoadTeamDictionaries", "Load Global Dictionaries", "Tools setup", _
        "Adds the Global custom dictionaries (Dictionaries sheet) to Word on this PC, so Global words are not marked as misspelled.", _
        "dictionary, spelling, custom dictionary, proofing", "Template", "Template", "No, it changes Word's dictionary list")
    s = s & "," & T("SKW_Layout.PageLimitCounter", "Page Limit Counter", "Layout", _
        "Report of the pages in each top-level part and the whole document against the Global page limits. Changes nothing.", _
        "page limit, page count, volumes, pages", "Pages and sections", "Whole document", "No, it only reports")
    s = s & "," & T("SKW_PageFit.FitToPageLimit", "Fit to Page Limit", "Layout", _
        "Counts this volume against its page limit, leaving out the pages the limit does not count, and lists what takes room: sizes and spacing looser than the RFP and Rules need (tick and press Tighten Ticked), and half-empty pages, empty paragraphs, short last lines and tables to look at by hand. Changes nothing until you press Tighten Ticked; Undo Last Fix goes back one fix at a time.", _
        "page limit, page count, over, volume, fit, spacing, line spacing, font size, margins, shorten, tighten, stationkeeper", "Pages and sections", "Whole document", "Yes; Undo Last Fix puts each fix back")
    s = s & "," & T("SKW_Layout.GraphicsAudit", "Graphics Audit", "Layout", _
        "Report of every picture, chart and shape: inline or floating, size, too wide, scaled up, no alt text, linked file missing. Changes nothing.", _
        "graphics, pictures, images, alt text, accessibility, figures", "Figures", "Whole document", "No, it only reports")
    s = s & "," & T("SKW_Output.MetadataCleanCopy", "Metadata Clean Copy", "Before delivery", _
        "Saves a copy beside the document without author, company, template path, document variables, Stationkeeper's hidden tags and other personal details. An earlier copy is kept: the new one gets a number. The open document is not changed.", _
        "metadata, clean, properties, author, personal information, delivery", "Whole document", "Whole document", "No, it saves a clean copy")
    s = s & "," & T("SKW_Output.PDFWithBookmarks", "PDF with Bookmarks", "Before delivery", _
        "Saves a PDF beside the document with bookmarks from the headings and tags for screen readers, without the file's personal details.", _
        "pdf, export, bookmarks, accessible, tagged", "Whole document", "Whole document", "No, it saves a PDF")
    s = s & "," & T("SKW_Styles.DeleteUnusedStyles", "Delete Unused Styles", "Styles", _
        "Clears the Styles pane down to what the document uses: lists the unused custom styles to delete and the unused built-in styles to hide (Word does not delete built-in styles), then asks before doing it. One Ctrl+Z undoes it.", _
        "styles, delete, unused, clean, styles pane, hide, purge", "Styles", "Whole document", "Yes, after it asks")
    s = s & "," & T("SKW_Styles.RemoveUnusedCustomStyles", "Remove Unused Custom Styles", "Styles", _
        "Deletes custom styles nobody uses (not applied, not on the Global list, not the base or next style of another). Lists what it deleted. One Ctrl+Z undoes it.", _
        "styles, cleanup, unused, delete styles", "Styles", "Whole document", "Yes")
    s = s & "," & T("SKW_Utils.UnlinkFieldsSelection", "Unlink Fields (Selection)", "Field Codes", _
        "Turns the fields in the selected text into plain text, so they never update again. Tables of contents and indexes stay fields. One Ctrl+Z undoes it.", _
        "unlink, fields, plain text, freeze", "Fields", "Selection", "Yes")
    s = s & "," & T("SKW_Utils.LockFieldsSelection", "Lock or Unlock Fields (Selection)", "Field Codes", _
        "Locks the fields in the selected text so updating fields leaves them as they are. When every field there is already locked, it unlocks them. One Ctrl+Z undoes it.", _
        "lock, fields, freeze, ctrl+f11", "Fields", "Selection", "Yes")
    s = s & "," & T("SKW_Utils.ConvertToTeamList", "Apply List Styles", "Technical Edit", _
        "Turns selected paragraphs that start with a typed bullet or number into the list styles (bullets and numbers) and takes the typed marker out. It changes only the document. One Ctrl+Z undoes it.", _
        "lists, bullets, numbering, list styles, apply, typed, technical edit", "Lists", "Selection", "Yes")
    s = s & "," & T("SKW_Utils.FitAllTables", "Fit All Tables", "Tables", _
        "Fits every table wider than the margins to the page width (or only the tables in the selection). One Ctrl+Z undoes it.", _
        "tables, fit, width, margins, autofit", "Tables", "Selection or whole document", "Yes")
    s = s & "," & T("SKW_Utils.GoToNextFinding", "Go to Next Finding", "Tools setup", _
        "Selects the next finding of the last report you ran, in the document it checked. Run it again for the one after.", _
        "next, finding, report, go to, jump", "Text", "Cursor position", "No, it only changes the view")
    s = s & "," & T("SKW_Utils.InstallToolShortcuts", "Install Tool Shortcuts", "Tools setup", _
        "Sets Ctrl+Alt+Shift shortcuts for the most used tools in this template, leaving keys already in use alone.", _
        "shortcuts, keyboard, keys", "Template", "Template", "It changes the template")
    s = s & "," & T("SKW_Utils.InsertAcronymList", "Insert Acronym List", "Acronyms", _
        "Inserts an Acronym and Definition table at the cursor: the acronyms used in this document that have a meaning, A to Z. One Ctrl+Z undoes it.", _
        "acronyms, list, table, insert, glossary", "Acronyms", "Cursor position", "Yes")
    s = s & "," & T("SKW_Utils.ResetParagraphToStyle", "Reset Paragraph to Style", "Styles", _
        "Puts the paragraph at the cursor or the selected paragraphs back to their style, removing all formatting set by hand. One Ctrl+Z undoes it.", _
        "reset, paragraph, style, ctrl+q, ctrl+space", "Styles", "Cursor position", "Yes")
    s = s & "," & T("SKP_Deck.DeckTextLeftovers", "Deck Leftovers", "PowerPoint", _
        "Report of speaker notes, comments, hidden slides and placeholder text in the deck open in PowerPoint. Changes nothing.", _
        "powerpoint, deck, notes, comments, hidden slides, placeholders, delivery", "Comments and tracking, Text", "Whole document", "No, it only reports")
    s = s & "," & T("SKP_Deck.DeckBannedPhrases", "Deck Banned Phrases", "PowerPoint", _
        "Report of the Global banned phrases in the deck. When it finds any, it offers to fix a copy: phrases with a replacement are replaced and each changed slide gets a comment. The open deck is not changed.", _
        "powerpoint, deck, banned, phrases, plain language", "Text", "Whole document", "No, it reports; a fix goes to a copy")
    s = s & "," & T("SKP_Deck.DeckAcronymCheck", "Deck Acronym Check (text only)", "PowerPoint", _
        "Report of the acronyms in the deck's text and whether each is spelled out. When some are not, it offers to fix a copy: each is spelled out at its first use in body text, with a slide comment. The open deck is not changed.", _
        "powerpoint, deck, acronyms", "Acronyms, Text", "Whole document", "No, it reports; a fix goes to a copy")
    s = s & "," & T("SKP_Deck.DeckFontAudit", "Deck Font Audit", "PowerPoint", _
        "Report of every font in the deck (slides, notes, masters, layouts, SmartArt), flagging ones not on the Fonts sheet. When it finds any, it offers to fix a copy: that text goes back to the theme fonts. The open deck is not changed.", _
        "powerpoint, deck, fonts", "Text", "Whole document", "No, it reports; a fix goes to a copy")
    s = s & "," & T("SKP_Deck.DeckSmallText", "Deck Small Text", "PowerPoint", _
        "Report of slide text smaller than the Global minimum (DeckMinFontSize). Changes nothing.", _
        "powerpoint, deck, font size, readability", "Text", "Whole document", "No, it only reports")
    s = s & "," & T("SKP_Deck.DeckAltTextAudit", "Deck Alt Text Audit", "PowerPoint", _
        "Report of pictures, charts, SmartArt, groups and media in the open deck without alt text. Changes nothing.", _
        "powerpoint, deck, alt text, accessibility, pictures", "Figures", "Whole document", "No, it only reports")
    s = s & "," & T("SKP_Deck.DeckOffSlideObjects", "Deck Off-Slide Objects", "PowerPoint", _
        "Report of shapes partly or wholly off the slide in the open deck. Changes nothing.", _
        "powerpoint, deck, off slide, shapes, layout", "Figures", "Whole document", "No, it only reports")
    s = s & "," & T("SKP_Deck.DeckTitlesCheck", "Deck Titles Check", "PowerPoint", _
        "Report of slides without a title and slides that share one. Changes nothing.", _
        "powerpoint, deck, titles, accessibility, outline", "Text", "Whole document", "No, it only reports")
    s = s & "," & T("SKP_Deck.DeckEmptyPlaceholders", "Deck Empty Placeholders", "PowerPoint", _
        "Report of empty placeholders left on slides of the open deck. Changes nothing.", _
        "powerpoint, deck, placeholders, click to add", "Text", "Whole document", "No, it only reports")
    s = s & "," & T("SKP_Deck.DeckDeliveryCopy", "Deck Delivery Copy", "PowerPoint", _
        "Saves a copy of the open deck beside it with no speaker notes, comments, hidden slides or personal details. The open deck is not changed.", _
        "powerpoint, deck, delivery, clean, notes, metadata", "Whole document", "Whole document", "No, it saves a clean copy")
    s = s & "," & T("SKP_Fix.DeckMediaList", "Deck Media List", "PowerPoint", _
        "Lists every picture, video, audio, chart, SmartArt, icon and embedded or linked object in the open deck by slide. Rename them (the Selection Pane shows the names), name them from their alt text, and jump to them.", _
        "powerpoint, deck, media, pictures, video, audio, rename, selection pane, images", "Figures", "Whole document", "Only shape names, when you rename")
    s = s & "," & T("SKP_Fix.DeckTemplateCheck", "Deck Template Check", "PowerPoint", _
        "Report of every master and layout against the Global template: pasted-in copies, foreign masters, unused ones, missing template layouts. When it finds any, it offers to fix a copy: move slides onto the template layouts and remove what is unused, or only remove unused layouts. The open deck is not changed.", _
        "powerpoint, deck, master, layouts, template, bloat, pasted slides", "Whole document", "Whole document", "No, it reports; a fix goes to a copy")
    s = s & "," & T("SKP_Fix.DeckOverlapCheck", "Deck Overlap Check", "PowerPoint", _
        "Report of slide content covering template elements (slide number, footer, date, marking banner, logos, title area), plus a copy with each overlap outlined in red. The open deck is not changed.", _
        "powerpoint, deck, overlap, covers, logo, footer, marking, banner", "Figures", "Whole document", "No, it reports and marks a copy")
    s = s & "," & T("SKP_Fix.DeckSlideNumberCheck", "Deck Slide Number Check", "PowerPoint", _
        "Report of slides with no number, layouts with no number placeholder, numbers typed as text and numbers moved or restyled. When it finds any, it offers to fix a copy. The open deck is not changed.", _
        "powerpoint, deck, slide numbers, page numbers, footer", "Page numbers", "Whole document", "No, it reports; a fix goes to a copy")
    s = s & "," & T("SKP_Tidy.DeckMarkingCheck", "Deck Marking Check", "PowerPoint", _
        "Report of slides without the Global footer (DeckFooterText) or the marking (DeckMarking, such as CUI or Proprietary). When some lack the footer, it offers to fix a copy: the footer goes on every slide. The open deck is not changed.", _
        "powerpoint, deck, marking, cui, proprietary, footer, banner, classification", "Headers and footers", "Whole document", "No, it reports; a fix goes to a copy")
    s = s & "," & T("SKP_Tidy.DeckTextOverflowCheck", "Deck Text Overflow Check", "PowerPoint", _
        "Report of text running past the bottom of its box or off the slide, and tables running off the slide. Changes nothing.", _
        "powerpoint, deck, overflow, text, fit, off slide", "Text", "Whole document", "No, it only reports")
    s = s & "," & T("SKP_Tidy.DeckLayoutDriftCheck", "Deck Layout Drift Check", "PowerPoint", _
        "Report of titles and other placeholders moved, resized or restyled away from their layout. When it finds any, it offers to fix a copy: they go back where the layout has them. The open deck is not changed.", _
        "powerpoint, deck, layout, title, drift, moved, placeholder, reset", "Layout", "Whole document", "No, it reports; a fix goes to a copy")
    s = s & "," & T("SKP_Tidy.DeckPictureCheck", "Deck Picture Check", "PowerPoint", _
        "Report of stretched pictures, pictures enlarged past 150 percent, and cropped pictures whose cut-off parts still travel in the file. When some are stretched, it offers to fix a copy. The open deck is not changed.", _
        "powerpoint, deck, pictures, images, stretched, distorted, cropped, resolution", "Figures", "Whole document", "No, it reports; a fix goes to a copy")
    s = s & "," & T("SKP_Tidy.DeckColorCheck", "Deck Color Check", "PowerPoint", _
        "Report of fill, line and text colors that are not the theme colors (or DeckExtraColors), with the nearest theme color. Changes nothing.", _
        "powerpoint, deck, colors, theme, brand, palette", "Whole document", "Whole document", "No, it only reports")
    s = s & "," & T("SKP_Tidy.DeckLanguageCheck", "Deck Language Check", "PowerPoint", _
        "Report of text marked with a proofing language other than the Global language (DeckLanguage, en-US by default). When it finds any, it offers to fix a copy. The open deck is not changed.", _
        "powerpoint, deck, language, proofing, spelling, dictionary", "Text", "Whole document", "No, it reports; a fix goes to a copy")
    s = s & "," & T("SKP_Tidy.DeckLinksCheck", "Deck Links Check", "PowerPoint", _
        "Report of linked pictures, objects and media, hyperlinks and embedded objects: missing files, links into one computer or someone's own folders, embedded files carrying their data. Changes nothing.", _
        "powerpoint, deck, links, hyperlinks, embedded, ole, broken, delivery", "Whole document", "Whole document", "No, it only reports")
    s = s & "," & T("SKP_Tidy.DeckTableStyleCheck", "Deck Table Style Check", "PowerPoint", _
        "Report of tables not in the Global table style (DeckTableStyle) and tables with no header row. When some are off style, it offers to fix a copy. The open deck is not changed.", _
        "powerpoint, deck, tables, table style, header row", "Tables", "Whole document", "No, it reports; a fix goes to a copy")
    s = s & "," & T("SKW_Review.DeliveryCheck", "Delivery Check", "Before delivery", _
        "Runs the document's checks in one go and makes one report: leftovers, broken references, tables of contents, styles, fonts, direct formatting, tables, captions, pagination, page limits, graphics, typed lists, acronyms and typography. Leave checks out with the DeliveryCheckSkip setting. Changes nothing.", _
        "delivery, final, check, all, preflight, review, before delivery", "Whole document", "Whole document", "No, it only reports")
    s = s & "," & T("SKP_Deck.DeckDeliveryCheck", "Deck Delivery Check", "PowerPoint", _
        "Runs every deck check in one go and makes one report, from leftovers and banned phrases to template, slide numbers, marking, pictures and table style. Leave checks out with the DeliveryCheckSkip setting. Changes nothing.", _
        "powerpoint, deck, delivery, final, check, all, preflight", "Whole document", "Whole document", "No, it only reports")
    s = s & "," & T("SKX_Book.BookCheck", "Book Check", "Excel", _
        "One report on the workbook open in Excel: formula errors, broken names, links to other files, hidden sheets, rows and columns, leftovers, banned phrases, acronyms, fonts and merged cells. Changes nothing.", _
        "excel, workbook, check, delivery, errors, names, links, hidden, comments, banned, acronyms, fonts, merged", "Whole document", "Whole document", "No, it only reports")
    s = s & "," & T("SKX_Book.BookDeliveryCopy", "Book Delivery Copy", "Excel", _
        "Saves a copy of the open workbook beside it with notes and comments out, links to other files turned into values, and personal details out. The open workbook is not changed.", _
        "excel, workbook, delivery, clean, comments, links, metadata", "Whole document", "Whole document", "No, it saves a clean copy")
    s = s & "," & T("SKW_Proof.ProofThisPC", "Work PC Proof 1: This PC and Word's Styles", "Work PC proofs", _
        "Finds out what this PC allows: Excel started from Word, settings and files kept on the PC, a Stationkeeper window, synced folders. Then, in a scratch document that is not saved, tries each of the 49 style settings and whether a value can be given back to the base style. The report holds setting names and counts only. Changes nothing.", _
        "proof, work pc, styles, excel, policy, check", "Template", "Template", "No, it only reports")
    s = s & "," & T("SKW_Proof.ProofThisDocumentStyles", "Work PC Proof 2: This Document's Styles", "Work PC proofs", _
        "Reads every paragraph and character style of the document in front: which of the 49 settings Word hands over, which differ from the base style, and which the style itself holds. Then makes the styles again in a scratch document and counts what came back different. Setting names and counts only: no style name and no value. Changes nothing.", _
        "proof, work pc, styles, round trip, capture, build, compare", "Styles", "Whole document", "No, it only reports")
    s = s & "," & T("SKW_Proof.ProofAWorkbook", "Work PC Proof 3: A Workbook", "Work PC proofs", _
        "Asks for a workbook. Times how long it takes to read whole, then saves one row to a copy through the tools' own writer and counts, tab by tab, whether the columns, hidden columns, folded columns and drop-downs are still there. The workbook you choose is only read; the copy is deleted.", _
        "proof, work pc, workbook, excel, save, columns, drop-downs, time", "Template", "Template", "No, it reads the workbook and works on a copy it deletes")
    s = s & "," & T("SKW_Proof.ProofSharedWorkbook", "Work PC Proof 4: A Shared Workbook", "Work PC proofs", _
        "Asks for a synced folder. The first run makes a scratch workbook there. Run it again while a colleague has that scratch workbook open: it writes one row and reports whether this PC saw the file as held, whether the row landed, and whether a conflict copy appeared. Only the scratch workbook is written.", _
        "proof, work pc, workbook, onedrive, sharepoint, sync, conflict, shared", "Template", "Template", "Only its own scratch workbook")
    s = s & WmTools() & QpTools() & "]}"
    SKW_ToolList = s
End Function

' 1.60.0 to 1.65.0: the ten tools from his own macro list (item 266), in a function of their own: a procedure may hold 64K.
Private Function WmTools() As String
    Dim s As String
    s = "," & T("SKW_FontSpace.ChangeFontsAndSpacing", "Change Fonts and Spacing", "Styles", _
        "Sets the font, the size or the line spacing of the styles you tick, of table styles, of the text in every table or of the selection. Each box is filled with the effort's or the Global value and says which; pick another for this document only. It says how many will change first.", _
        "font, size, line spacing, change all fonts, table text, styles, calibri, arial, normal", "Styles, Tables, Text", "Whole document or the selection", "Yes; one Undo puts it back")
    s = s & "," & T("SKW_PageSet.PageSetupTool", "Page Setup", "Layout", _
        "Sets margins, header and footer distance, paper direction and line numbers for the whole document or the sections you tick, and fits headers and footers to the text width. Landscape Here makes the selected pages or table a landscape section with headers that fit.", _
        "margins, landscape, portrait, orientation, line numbers, header distance, sections, page setup", "Pages and sections, Headers and footers", "Whole document or the sections you tick", "Yes; one Undo puts it back")
    s = s & "," & T("SKW_FindMark.FindAndHighlight", "Find and Highlight", "Technical Edit", _
        "Finds words, words that begin a set way, placeholders such as TBD, text in a style or a font, fonts not allowed, extra spaces, foot and inch marks or the headings of a level, and lists every place with Show. Highlight them in a color or select them together. Clear Highlighting takes out one color or all. A search can be saved by name.", _
        "find, highlight, clear highlighting, select, tbd, words, requirement numbers, fonts, color", "Text", "Whole document", "Highlighting only; one Undo puts it back")
    s = s & "," & T("SKW_CleanUp.CleanUpDocument", "Clean Up Document", "Before delivery", _
        "Lists what is left over, with how many of each: section breaks, page breaks, empty paragraphs, paragraph marks in the selected text, extra spaces, non-breaking spaces, hidden text, header and footer content, resolved comments, names on comments and bookmarks. Tick what to clean up. It works in a copy unless you untick that.", _
        "clean, remove, section breaks, page breaks, empty paragraphs, spaces, hidden text, comments, bookmarks, headers, names", "Text, Pages and sections, Comments and tracking", "Whole document", "Works in a copy, or here with one Undo")
    s = s & "," & T("SKW_Export.ExportCommentsAndChanges", "Export Comments and Changes", "Before delivery", _
        "Writes the comments or tracked changes of the open document, or the comments or speaker notes of the deck open in PowerPoint, to a new Excel workbook or Word table: everyone's or one reviewer's, with page and line numbers if you want them.", _
        "export, comments, tracked changes, reviewer, excel, table, speaker notes, powerpoint, comment matrix", "Comments and tracking", "Whole document", "No, it writes a new file")
    s = s & "," & T("SKW_SavePart.SavePartAsNewDocument", "Save Part as a New Document", "Layout", _
        "Saves the page the cursor is on, the selected text, or each Heading 1 section in a folder of its own, as a new document. Styles, pages, headers, footers and numbers stay as they were.", _
        "split, save page, extract, section, selection, new document, heading 1, separate files", "Whole document", "One page, the selection or each section", "No, it saves new documents")
    s = s & "," & T("SKW_Margins.ContentPastMargins", "Content Past the Margins", "Layout", _
        "Lists tables, pictures, shapes and hung text that reach past the left or right margin and by how much, and the pages larger than a letter page, such as 11 x 17. Changes nothing.", _
        "margins, wide, tables, pictures, overflow, foldout, 11 x 17, page size", "Pages and sections, Tables, Pictures", "Whole document", "No, it only reports")
    s = s & "," & T("SKW_ListRef.RestartListNumbering", "Restart List Numbering", "Styles", _
        "Starts a numbered list again at the paragraph the cursor is in, or the first numbered list after every heading of a level, and says how many first. It can also put a number that counts by itself inside a line of text, such as (a).", _
        "lists, numbering, restart, start at 1, continue, heading, listnum, inline number", "Lists", "Here or the whole document", "Yes; one Undo puts it back")
    s = s & "," & T("SKW_ListRef.CrossReferenceNumberOnly", "Cross-reference: Number Only", "Cross-references", _
        "Takes the word Figure or Table off cross-references to captions, so Figure 3 reads 3, as in Figures 3 and 4. They stay cross-references and follow the caption. Works on the selected text, or the whole document when nothing is selected, and asks with the count first.", _
        "cross-reference, number only, figure, table, label, caption, fields", "Fields", "Whole document or the selection", "Yes; one Undo puts it back")
    s = s & "," & T("SKW_RefRange.AddCrossReference", "Cross-references", "Cross-references", _
        "One window for every cross-reference: what each reads, the sentence it is in, where it points, and which to look at. Point one elsewhere, make a typed one live, or fix the sure ones in one press. Insert puts in a new one: a table, figure, exhibit, section or subsection, with or without its title or page, a range such as Tables 2-1 through 2-6, or a list. The joining word starts as the one on Rules, and you can change it for one range. Looking changes nothing.", _
        "cross-references, insert cross-reference, list, review, repair, broken, lost, old number, typed, reference, range, table, figure, exhibit, section, on page, through, several, live numbers", "Fields", "Whole document", "Yes; one Undo takes it out")
    s = s & "," & T("SKW_FieldNeed.AddFieldCode", "Insert Field Code", "Field Codes", _
        "Puts in a field code you pick by what it does: a page number with its total, the heading a page is in, a caption number by chapter. It asks one or two questions, shows an example and writes the code. The list is the effort's, from Stationkeeper.", _
        "field, field code, page number, page of, header, footer, styleref, seq, caption, chapter, table of figures, date saved", "Fields", "At the cursor", "Yes; one Undo takes it out")
    s = s & "," & T("SKP_Layouts.DeckLayouts", "Deck Layouts", "PowerPoint", _
        "Lists every slide layout of the open deck with its master and how many slides use it. Give a layout to all slides, the slides on another layout or slides by number, and take out layouts no slide uses. The open deck is not changed.", _
        "powerpoint, deck, layouts, masters, unused, count, slides, apply layout", "Whole document", "Whole document", "No, a fix goes to a copy")
    WmTools = s
End Function

' 1.66.0: Quick Parts, the table fix and the numbers (item 269).
Private Function QpTools() As String
    Dim s As String
    s = "," & T("SKW_Parts.QuickParts", "Quick Parts", "Layout", _
        "The effort's Quick Parts in a window beside the document: search, put one in at the cursor, save the selection as one or in place of one for this effort only, and update the ones in this document that have changed since. It updates only a document on the effort's template.", _
        "quick parts, building blocks, insert, save, replace, out of date, update, header, footer, cover, marking, table", "Text, Tables, Headers and footers", "Whole document or the selection", "Yes; one Undo puts it back")
    s = s & "," & T("SKW_FixTable.FixThisTable", "Fix This Table", "Tables", _
        "Gives the table at the cursor the look of one of the effort's table Quick Parts: styles for the caption, header and body rows, fonts, fills, lines, widths and the caption's number. Words and merged cells stay. It remembers the design and can fix every table in a copy.", _
        "table, quick part, format, caption row, header row, fonts, borders, shading, fix, design", "Tables", "Table at the cursor", "Yes; one Undo puts it back")
    s = s & "," & T("SKW_Numbers.FixNumbers", "Update Field Codes", "Field Codes", _
        "Brings every field code up to date in one press: caption and page numbers, lists and cross-references. Typed caption numbers become real ones, and caption and page numbers follow the effort's Formatting. A reference whose caption or heading was moved or retyped is pointed to it again. Lists what it put right and what it could not fix. Fields that pull in outside files are kept as they are. On another template it only brings up to date what is there.", _
        "fix numbers, safe update all fields, f9, toc, refresh, caption, numbering, figure, table, page numbers, fields, cross-references, lost, broken, reference source not found, repair, update, fix", "Fields", "Whole document", "Yes; one Undo puts it back")
    QpTools = s
End Function

Private Function T(ByVal run As String, ByVal title As String, ByVal cat As String, ByVal desc As String, _
                   ByVal kw As String, ByVal affects As String, ByVal works As String, ByVal changes As String) As String
    T = "{""Macro"": """ & run & """, ""Title"": """ & title & """, ""Category"": """ & cat & """, ""Description"": """ & desc & _
        """, ""Keywords"": """ & kw & """, ""Affects"": """ & affects & """, ""Works on"": """ & works & _
        """, ""Changes"": """ & changes & """, ""Show in menu"": ""Yes"", ""Stationkeeper"": """ & SkKind(run) & """" & SkWas(run) & "}"
End Function

' 1.52.0 (MC1; his card 2026-12-20 17:34 MT, "Update rows still as shipped"): the titles and categories earlier releases
' shipped for a tool, joined with "|". On update the menu gives a row still holding one of them this release's; a row
' changed by hand keeps its own. Read from this module's history (every release that changed a title or category).
Private Function SkWas(ByVal run As String) As String
    Dim t As String, c As String
    Select Case LCase$(Mid$(run, InStr(run, ".") + 1))
        Case "keepwithnextaudit": t = "Keep-With-Next Audit"
        Case "typedlistsfinder": c = "Lists"
        Case "bannedphrasesreview": c = "Before delivery"
        Case "importteamstyles": t = "Import Team Styles"
        Case "nonallowedstylereport": t = "Non-Allowed Style Report"
        Case "loadteamdictionaries": t = "Load Team Dictionaries"
        Case "typographysweep": c = "Text"
        Case "converttoteamlist": t = "Convert to Team List|Convert to Global List": c = "Lists"
        Case "lockfieldsselection": t = "Lock Fields (Selection)": c = "Fields"
        Case "fixnumbers": t = "Fix Numbers": c = "Fields"
        Case "addcrossreference": t = "Insert Cross-reference"
        Case "findbrokenreferences", "fieldcodereport", "stylecrossreferences", "toccheck", "unlinkfieldsselection", "crossreferencenumberonly": c = "Fields"
        Case "applycrossreferencefixes": c = "Technical Edit"
        Case "capturestyles": t = "Capture Styles to the Global Standards"
    End Select
    If Len(t) > 0 Then SkWas = ", ""Shipped titles"": """ & t & """"
    If Len(c) > 0 Then SkWas = SkWas & ", ""Shipped categories"": """ & c & """"
End Function

' 1.52.0: categories earlier releases shipped that no tool has now (Fields since 1.67.0: Cross-references and Field Codes). The menu drops one that no row uses.
Public Function SKW_RetiredCategories() As String
    SKW_RetiredCategories = "Lists|Text|Fields"
End Function

' 1.67.0: tools an earlier release had that are another tool now, old>new, joined with |. The old Sub stays in the code, so a
' shortcut set to it works; the menu drops its row, and a pin on it counts for the new one.
Public Function SKW_RetiredTools() As String
    SKW_RetiredTools = "SKW_Fields.SafeUpdateAllFields>SKW_Numbers.FixNumbers"
End Function

' Tools that read team rules (the standards workbook now, the effort's data once linked) are
' "Built for Stationkeeper": they run on their own. The rest are general tools with no tie.
Private Function SkKind(ByVal run As String) As String
    Const BUILT As String = "|QuickParts|FixThisTable|FixNumbers|MakeStandardsWorkbook|ChooseStandardsWorkbook|ChooseEffortStandardsWorkbook|CaptureStyles|CaptureBannedPhrase|CaptureHeadingNumbering|StyleCrossReferences|PreDeliveryLeftovers|StyleInspector|" & _
        "NonAllowedStyleReport|DirectFormattingReport|ClearDirectFormattingSelection|TableStandardsAudit|" & _
        "BannedPhrasesReview|CaptionAudit|ImportTeamStyles|RemapStyle|KeepWithNextAudit|" & _
        "AcronymQuickCheck|ApplyFirstUseFixes|FirstUse|NotATermHere|AddToExclusionList|LoadTeamDictionaries|PageLimitCounter|FitToPageLimit|RemoveUnusedCustomStyles|DeleteUnusedStyles|" & _
        "ConvertToTeamList|InsertAcronymList|DeliveryCheck|DeckTextLeftovers|DeckBannedPhrases|DeckAcronymCheck|DeckFontAudit|" & _
        "DeckSmallText|DeckTemplateCheck|DeckSlideNumberCheck|DeckMarkingCheck|DeckLanguageCheck|DeckTableStyleCheck|DeckColorCheck|" & _
        "DeckDeliveryCheck|BookCheck|TableRolesCheck|ApplyTableRolesHere|AssignTableRole|ShowTableRoles|" & _
        "QuickTableFormatHere|QuickTableFormatAll|QuickCaptionFormatHere|QuickCaptionFormatAll|CaptionNumberingCheck|FixCaptionNumberHere|PageNumberChapters|PageNumberRestart|" & _
        "KeepTogether|TechnicalEdit|FixCapitals|MakeLowerCaseHere|AddAsProperNoun|TechnicalEditLists|RulesInUse|MarkWrongForms|ShowChoicesOnPurpose|TakeOutStationkeeperComments|FixDashesAndNumbers|FixListPunctuation|FixHeadingCase|ApplyCrossReferenceFixes|AddCrossReference|AddFieldCode|ChangeFontsAndSpacing|PageSetupTool|FindAndHighlight|"
    If InStr(1, BUILT, "|" & Mid$(run, InStr(run, ".") + 1) & "|", vbTextCompare) > 0 Then
        SkKind = "Built for Stationkeeper"
    Else
        SkKind = "Not related"
    End If
End Function
