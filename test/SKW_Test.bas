Attribute VB_Name = "SKW_Test"
' Test harness for Stationkeeper Tools. Imported into the sample template by test.ps1
' after the tools are installed. Every function returns text for test.ps1 to check.
Option Explicit
Private mPP As Object
Private mPPMine As Boolean
Private mXL As Object

Private Function ReportText() As String
    If SKW_LastReport Is Nothing Then ReportText = "(no report)": Exit Function
    ReportText = Replace(Replace(SKW_LastReport.Content.Text, Chr(13) & Chr(7), " | "), vbCr, " / ")
End Function

Private Sub CloseReport()
    On Error Resume Next
    If Not SKW_LastReport Is Nothing Then SKW_LastReport.Close SaveChanges:=0
    Set SKW_LastReport = Nothing
End Sub

Private Function AddPara(ByVal d As Object, ByVal txt As String, Optional ByVal styleName As String = "Normal") As Object
    Dim r As Object
    Set r = d.Content
    r.Collapse 0
    r.InsertAfter txt & vbCr
    Set r = d.Paragraphs(d.Paragraphs.Count - 1).Range
    r.Style = d.Styles(styleName)
    Set AddPara = r
End Function

Private Function AtEnd(ByVal d As Object) As Object
    Dim r As Object
    Set r = d.Content
    r.Collapse 0
    r.MoveEnd wdCharacter, -1
    Set AtEnd = r
End Function

Private Function FindText(ByVal d As Object, ByVal txt As String) As Object
    Dim r As Object
    Set r = d.Content
    With r.Find
        .ClearFormatting
        .Text = txt
        .MatchCase = True
        .Forward = True
        .Wrap = wdFindStop
    End With
    If r.Find.Execute Then Set FindText = r
End Function

' Steps on Word's Undo list for the active document (the Undo button's list).
Public Function TW_UndoList() As String
    Dim c As Object, i As Long, s As String
    Set c = Application.CommandBars.FindControl(, 128)
    For i = 1 To c.ListCount
        If i <= 3 Then s = s & " | " & c.List(i)
    Next
    TW_UndoList = c.ListCount & s
End Function

' Runs every report tool. They must leave the Undo list as it was.
Public Function TW_AllReports() As String
    Dim s As String, v As Variant
    SKW_Quiet = True
    For Each v In Array("SKW_FindBrokenReferences", "SKW_FieldCodeReport", "SKW_PreDeliveryLeftovers", "SKW_NonAllowedStyleReport", _
                        "SKW_DirectFormattingReport", "SKW_TableStandardsAudit", "SKW_StyleInspector", "SKW_SectionMap", "SKW_CaptionAudit", _
                        "SKW_KeepWithNextAudit", "SKW_BreakHygiene", "SKW_TypedListsFinder", "SKW_TOCCheck", "SKW_AcronymQuickCheck", _
                        "SKW_TypographySweep", "SKW_FontNotAllowed", "SKW_PageLimitCounter", "SKW_GraphicsAudit")
        s = s & v & ": " & Application.Run(CStr(v)) & " / "
        CloseReport
    Next
    TW_AllReports = s
End Function

Public Function TW_ToolCount() As String
    Dim m As Object, e As Object, n As Long, s As String
    Set m = SK_LoadModel()
    For Each e In m("entries")
        If e("run") Like "SK[WPX]_*" Then
            n = n + 1
            s = s & " " & e("run") & "[" & SK_EntryStatus(e) & "/" & e("category") & "/" & e("workson") & "/" & e("shown") & "]"
        End If
    Next
    TW_ToolCount = n & " |" & s
End Function

Public Function TW_MakeStandards(ByVal path As String) As String
    SKW_Quiet = True
    TW_MakeStandards = SKW_MakeStandardsWorkbook(path, False) & " ## " & SKW_StandardsSummary() & " ## " & SKW_StdNote()
End Function

Public Function TW_NoStandards() As String
    Dim p As String
    p = SKW_StandardsPath()
    SKW_SetStandardsPath ""
    TW_NoStandards = p
End Function

Public Function TW_UseStandards(ByVal p As String) As String
    SKW_Quiet = True
    TW_UseStandards = SKW_ChooseStandards(p)
End Function

' Builds a document with one of each problem the tools look for.
Public Function TW_BuildDefects() As String
    Dim d As Object, r As Object, st As Object, t As Object, i As Long, f As Object
    SKW_Quiet = True
    Set d = ActiveDocument
    d.TrackRevisions = False
    d.Content.Delete
    d.Content.InsertAfter "Contents" & vbCr
    d.Paragraphs(1).Style = d.Styles(wdStyleNormal)
    Set r = AddPara(d, "Introduction", "Heading 1")
    d.Bookmarks.Add "Intro", d.Paragraphs(2).Range
    AddPara d, "Good paragraph with a bold word and H2O written with a subscript."
    Set r = FindText(d, "bold"): r.Font.Bold = True
    Set r = FindText(d, "H2O"): r.Characters(2).Font.Subscript = True
    Set r = AddPara(d, "Paragraph typed in Arial by hand with kept bold.")
    r.MoveEnd wdCharacter, -1
    r.Font.Name = "Arial": r.Font.Size = 14
    Set r = FindText(d, "kept"): r.Font.Bold = True
    Set r = AddPara(d, "Paragraph with extra space after.")
    r.ParagraphFormat.SpaceAfter = 30
    On Error Resume Next
    Set st = d.Styles("Fancy Body")
    On Error GoTo 0
    If st Is Nothing Then
        Set st = d.Styles.Add("Fancy Body", wdStyleTypeParagraph)
        st.BaseStyle = "Normal"
        st.Font.Name = "Courier New"
    End If
    AddPara d, "Custom style paragraph.", "Fancy Body"
    Set r = AddPara(d, "Gone target text.")
    r.MoveEnd wdCharacter, -1
    d.Bookmarks.Add "Gone", r
    AddPara d, "Good ref: X. Broken ref: Y."
    Set r = FindText(d, "X.")
    r.MoveEnd wdCharacter, -1
    d.Fields.Add r, wdFieldEmpty, "REF Intro \h", False
    Set r = FindText(d, "Y.")
    r.MoveEnd wdCharacter, -1
    d.Fields.Add r, wdFieldEmpty, "REF Gone \h", False
    d.Bookmarks("Gone").Delete
    AddPara d, "Placeholder: TBD and [insert name]."
    Set r = AddPara(d, "Secret hidden note.")
    r.MoveEnd wdCharacter, -1
    r.Font.Hidden = True
    Set r = AddPara(d, "Highlighted text.")
    r.MoveEnd wdCharacter, -1
    r.HighlightColorIndex = wdYellow
    Set r = AddPara(d, "Commented text.")
    d.Comments.Add r, "Please check this."
    d.TrackRevisions = True
    AtEnd(d).InsertAfter "Inserted with tracking." & vbCr
    d.TrackRevisions = False
    AddPara d, "Included: Z."
    Set r = FindText(d, "Z.")
    r.MoveEnd wdCharacter, -1
    ' Added as a QUOTE field and recoded, so Word never tries the outside file (that asks a security question).
    Set f = d.Fields.Add(r, wdFieldEmpty, "QUOTE ""Old included text""", False)
    f.Code.Text = " INCLUDETEXT ""C:\\NoSuchFolder\\missing.docx"" "
    AddPara d, "Link to nowhere."
    Set r = FindText(d, "nowhere")
    d.Hyperlinks.Add r, "", "NoSuchPlace"
    ' Good table with a caption above.
    AddPara d, "Table : Good table", "Caption"
    Set r = FindText(d, "Table :")
    r.Collapse 0
    r.Move wdCharacter, -1
    d.Fields.Add r, wdFieldEmpty, "SEQ Table \* ARABIC", False
    Set r = AddPara(d, "")
    Set t = d.Tables.Add(r, 3, 3)
    t.Style = "Table Grid"
    t.Rows(1).HeadingFormat = True
    t.Rows.AllowBreakAcrossPages = False
    t.AutoFitBehavior wdAutoFitWindow
    t.Cell(1, 1).Range.Text = "Good head"
    ' Bad table: no caption, long, header does not repeat, rows break, wider than the margins.
    AddPara d, "Text between tables."
    Set r = AddPara(d, "")
    Set t = d.Tables.Add(r, 60, 3)
    t.Style = "Table Normal"
    t.Rows(1).HeadingFormat = False
    t.Rows.AllowBreakAcrossPages = True
    t.PreferredWidthType = wdPreferredWidthPoints
    t.PreferredWidth = 648
    For i = 1 To 3
        t.Columns(i).Width = 216
    Next
    t.Cell(1, 1).Range.Text = "Bad head"
    ' Floating table.
    AddPara d, "More text."
    Set r = AddPara(d, "")
    Set t = d.Tables.Add(r, 2, 2)
    t.Style = "Table Grid"
    t.Rows.WrapAroundText = True
    t.Cell(1, 1).Range.Text = "Float head"
    AddPara d, "The end."
    ' Contents at the top, page number in the footer.
    Set r = d.Paragraphs(1).Range
    r.MoveEnd wdCharacter, -1
    d.TablesOfContents.Add r, True, 1, 3
    d.Sections(1).Footers(wdHeaderFooterPrimary).Range.Fields.Add d.Sections(1).Footers(wdHeaderFooterPrimary).Range, wdFieldPage, "", False
    d.Range(0, 0).Select
    TW_BuildDefects = "paras=" & d.Paragraphs.Count & " tables=" & d.Tables.Count & " fields=" & d.Fields.Count & _
        " pages=" & d.ComputeStatistics(wdStatisticPages)
End Function

Public Function TW_Broken() As String
    Dim s As String
    SKW_Quiet = True
    s = SKW_FindBrokenReferences() & " ## " & ReportText()
    CloseReport
    TW_Broken = s
End Function

Public Function TW_FieldReport() As String
    Dim s As String
    SKW_Quiet = True
    s = SKW_FieldCodeReport() & " ## " & ReportText()
    CloseReport
    TW_FieldReport = s
End Function

Public Function TW_Leftovers() As String
    Dim s As String
    SKW_Quiet = True
    s = SKW_PreDeliveryLeftovers() & " ## " & ReportText()
    CloseReport
    TW_Leftovers = s
End Function

Public Function TW_Inspector() As String
    SKW_Quiet = True
    FindText(ActiveDocument, "typed in Arial").Select
    Selection.Collapse wdCollapseStart
    TW_Inspector = Replace(SKW_StyleInspector(), vbCr, " / ")
End Function

Public Function TW_NonAllowed() As String
    Dim s As String
    SKW_Quiet = True
    s = SKW_NonAllowedStyleReport() & " ## " & ReportText()
    CloseReport
    TW_NonAllowed = s
End Function

Public Function TW_Direct() As String
    Dim s As String
    SKW_Quiet = True
    s = SKW_DirectFormattingReport() & " ## " & ReportText()
    CloseReport
    TW_Direct = s
End Function

Public Function TW_Clear() As String
    Dim d As Object, r As Object, s As String, p As Object
    SKW_Quiet = True
    Set d = ActiveDocument
    Set r = FindText(d, "Paragraph typed in Arial")
    r.Expand wdParagraph
    Set p = FindText(d, "Paragraph with extra space after.")
    r.End = p.End
    r.Select
    s = SKW_ClearDirectFormattingSelection()
    s = s & " ## font=" & FindText(d, "typed in Arial").Font.Name & " size=" & FindText(d, "typed in Arial").Font.Size & _
        " kept=" & FindText(d, "kept").Font.Bold & " after=" & FindText(d, "extra space after").Paragraphs(1).SpaceAfter
    d.Undo 1
    s = s & " ## undo: font=" & FindText(d, "typed in Arial").Font.Name & " after=" & FindText(d, "extra space after").Paragraphs(1).SpaceAfter
    TW_Clear = s
End Function

Public Function TW_Coauthor() As String
    Dim s As String
    SKW_Quiet = True
    SKW_ForceCoauthored = True
    FindText(ActiveDocument, "Paragraph typed in Arial").Select
    s = "clear: " & SKW_ClearDirectFormattingSelection() & " ## report: " & SKW_FindBrokenReferences()
    CloseReport
    SKW_ForceCoauthored = False
    TW_Coauthor = Replace(s, vbCr, " / ")
End Function

Public Function TW_Tables() As String
    Dim s As String
    SKW_Quiet = True
    s = SKW_TableStandardsAudit() & " ## " & ReportText()
    CloseReport
    TW_Tables = s
End Function

' Read after test.ps1 presses Undo once. Undo inside the same macro run is not reliable in Word
' (its undo list settles after the macro ends), and a person presses Ctrl+Z after the run anyway.
Public Function TW_TableState() As String
    With ActiveDocument.Tables(2)
        TW_TableState = "style=" & .Style.NameLocal & " head=" & .Rows(1).HeadingFormat & " break=" & .Rows.AllowBreakAcrossPages & _
            " widthType=" & .PreferredWidthType & " width=" & .PreferredWidth
    End With
End Function

Public Function TW_SafeUpdate() As String
    Dim d As Object, f As Object, inc As Object, s As String, before As String, ref As String
    SKW_Quiet = True
    Set d = ActiveDocument
    For Each f In d.Fields
        If f.Type = wdFieldIncludeText Then Set inc = f
    Next
    before = inc.Result.Text
    d.TrackRevisions = True
    s = Replace(SKW_FixNumbers(), vbCr, " / ")
    If Not SKW_LastReport Is Nothing Then SKW_LastReport.Close SaveChanges:=0
    d.Activate
    For Each f In d.Fields
        If f.Type = wdFieldRef And InStr(f.Code.Text, "Gone") > 0 Then ref = f.Result.Text
    Next
    s = s & " ## include same=" & (inc.Result.Text = before) & " locked=" & inc.Locked & " brokenref=" & Left$(ref, 6) & _
        " track=" & d.TrackRevisions & " toc=" & d.TablesOfContents.Count
    d.TrackRevisions = False
    TW_SafeUpdate = s
End Function

Public Function TW_MenuRun() As String
    Dim n As Long, ok As Boolean
    SKW_Quiet = True
    n = Documents.Count
    ok = SK_RunMacro("SKW_Fields.FieldCodeReport", "Field Code Report")
    TW_MenuRun = "ran=" & ok & " newdocs=" & (Documents.Count - n) & " state=" & SK_TestState("SKW_Fields.FieldCodeReport")
    CloseReport
End Function

Public Function TW_TestAll() As String
    Dim m As Object, n As Long, s As String
    SKW_Quiet = False      ' the tester itself asks the tools to stay quiet
    n = Documents.Count
    Set m = SK_LoadModel()
    SK_Health m
    s = Replace(SK_TestAll(m, False), vbCr, " / ")
    TW_TestAll = s & " | docs before=" & n & " after=" & Documents.Count & " quiet flag=" & GetSetting("Stationkeeper Tools", "Run", "quiet", "")
End Function

' ---------------------------------------------------------------------
' 0.5.0: batch 2 defects and checks
' ---------------------------------------------------------------------
Private Function TinyBmp() As String
    Dim p As String, f As Integer, b() As Byte, i As Long, hdr As Variant
    p = Environ$("TEMP") & "\skw_test.bmp"
    hdr = Array(66, 77, 58, 0, 0, 0, 0, 0, 0, 0, 54, 0, 0, 0, 40, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0, 1, 0, 24, 0, 0, 0, 0, 0, 4, 0, 0, 0, _
                19, 11, 0, 0, 19, 11, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 255, 0)
    ReDim b(0 To UBound(hdr))
    For i = 0 To UBound(hdr)
        b(i) = hdr(i)
    Next
    f = FreeFile
    Open p For Binary Access Write As #f
    Put #f, 1, b
    Close #f
    TinyBmp = p
End Function

Public Function TW_BuildDefects2() As String
    Dim d As Object, r As Object, bmp As String, n As Long
    SKW_Quiet = True
    Set d = ActiveDocument
    d.TrackRevisions = False
    AddPara d, "We utilize tools in order to win and/or lose."
    AddPara d, ChrW(8226) & " Typed bullet one"
    AddPara d, "1. Typed number one"
    AddPara d, "a) Typed letter one"
    Set r = AddPara(d, "Real list item")
    r.ListFormat.ApplyBulletDefault
    Set r = AddPara(d, "After the list.")
    r.ListFormat.RemoveNumbers
    AddPara d, ""
    AddPara d, ""
    AddPara d, ""
    AddPara d, "After the gap."
    Set r = AddPara(d, "Ends with a line break")
    r.MoveEnd wdCharacter, -1
    r.InsertAfter Chr(11)
    Set r = AddPara(d, "Before break")
    r.MoveEnd wdCharacter, -1
    r.Collapse 0
    r.InsertBreak wdPageBreak
    AddPara d, "After break"
    Set r = AddPara(d, "Loose heading", "Heading 2")
    r.ParagraphFormat.KeepWithNext = False
    AddPara d, "Text under the loose heading."
    AddPara d, "Heading added later", "Heading 1"
    AddPara d, "Text under the later heading."
    bmp = TinyBmp()
    Set r = AddPara(d, "")
    r.Collapse wdCollapseStart
    d.InlineShapes.AddPicture bmp, False, True, r
    AddPara d, "Figure : Good figure", "Caption"
    Set r = FindText(d, "Figure :")
    r.Collapse 0
    r.Move wdCharacter, -1
    d.Fields.Add r, wdFieldEmpty, "SEQ Figure \* ARABIC", False
    Set r = AddPara(d, "")
    r.Collapse wdCollapseStart
    d.InlineShapes.AddPicture bmp, False, True, r
    AddPara d, "Figure 7: Typed number", "Caption"
    Set r = AtEnd(d)
    r.InsertBreak wdSectionBreakNextPage
    n = d.Sections.Count
    d.Sections(n).PageSetup.Orientation = wdOrientLandscape
    d.Sections(n).Footers(wdHeaderFooterPrimary).LinkToPrevious = False
    AddPara d, "Landscape section."
    d.Range(0, 0).Select
    TW_BuildDefects2 = "sections=" & d.Sections.Count & " pictures=" & d.InlineShapes.Count & " pages=" & d.ComputeStatistics(wdStatisticPages)
End Function

Public Function TW_Report(ByVal fn As String) As String
    Dim s As String
    SKW_Quiet = True
    s = Application.Run(fn) & " ## " & ReportText()
    CloseReport
    TW_Report = s
End Function

Public Function TW_Banned() As String
    Dim d As Object, s As String, n0 As Long
    SKW_Quiet = True
    Set d = ActiveDocument
    d.Range(0, 0).Select
    n0 = d.Comments.Count
    s = Replace(SKW_BannedPhrasesReview(), vbCr, " / ")
    s = s & " ## comments+" & (d.Comments.Count - n0) & " text=" & Trim$(FindText(d, "tools").Paragraphs(1).Range.Text) & " track=" & d.TrackRevisions
    TW_Banned = s
End Function

Public Function TW_StyleCount(ByVal nm As String) As String
    TW_StyleCount = SKW_StyleRanges(ActiveDocument.Content, ActiveDocument.Styles(nm)).Count
End Function

Public Function TW_Remap() As String
    SKW_Quiet = True
    TW_Remap = Replace(SKW_RemapStyle("Fancy Body>Normal|No Such Style>Normal"), vbCr, " / ")
End Function

Public Function TW_SetNormalSize(ByVal sz As String) As String
    ActiveDocument.Styles("Normal").Font.Size = CSng(sz)
    TW_SetNormalSize = ActiveDocument.Styles("Normal").Font.Size
End Function

Public Function TW_NormalSize() As String
    TW_NormalSize = ActiveDocument.Styles("Normal").Font.Size
End Function

Public Function TW_Import() As String
    SKW_Quiet = True
    TW_Import = Replace(SKW_ImportTeamStyles(""), vbCr, " / ")
End Function

' ---------------------------------------------------------------------
' 0.6.0: batch 3
' ---------------------------------------------------------------------
Public Function TW_BuildDefects3(ByVal savePath As String) As String
    Dim d As Object, st As Object
    SKW_Quiet = True
    Set d = ActiveDocument
    d.TrackRevisions = False
    AddPara d, "Request for Proposal (RFP) text."
    AddPara d, "The SOW covers the work."
    AddPara d, "Statement of Work (SOW) is the scope."
    AddPara d, "Typos  here ,and ""straight"" quotes -- dash ... end. "
    AddPara d, "We recieve teh data."
    On Error Resume Next
    Set st = d.Styles("Unused Custom")
    On Error GoTo 0
    If st Is Nothing Then
        d.Styles.Add "Unused Custom", wdStyleTypeParagraph
        d.Styles.Add "Unused Char", wdStyleTypeCharacter
    End If
    If d.InlineShapes.Count > 0 Then d.InlineShapes(1).AlternativeText = "Red dot"
    d.BuiltInDocumentProperties("Author") = "Test Author"
    d.BuiltInDocumentProperties("Company") = "Test Company"
    ' 1.69.0 (HT-1): Stationkeeper's hidden tags, in the text and the header, beside one of Word's own
    d.Bookmarks.Add "_SKP_55555555_66666666", d.Paragraphs(1).Range
    d.Bookmarks.Add "_SKP_55555555_66666666_2", d.Sections(1).Headers(1).Range
    d.Bookmarks.Add "_SKA3FC01B", d.Paragraphs(2).Range
    d.Bookmarks.Add "_Ref690000001", d.Paragraphs(2).Range
    d.CustomDocumentProperties.Add "SK Template", False, 4, "Kestrel Volume"
    d.SaveAs2 FileName:=savePath, FileFormat:=wdFormatXMLDocument
    d.Range(0, 0).Select
    TW_BuildDefects3 = "saved=" & d.FullName
End Function

Public Function TW_Dictionaries() As String
    TW_Dictionaries = Replace(SKW_LoadTeamDictionaries(), vbCr, " / ")
End Function

Public Function TW_Clean(ByVal target As String) As String
    Dim s As String, c As Object, a As String
    SKW_Quiet = True
    s = Replace(SKW_MetadataCleanCopy(target), vbCr, " / ")
    Set c = Documents.Open(FileName:=target, ReadOnly:=True, AddToRecentFiles:=False, Visible:=False)
    a = c.BuiltInDocumentProperties("Author") & "|" & c.BuiltInDocumentProperties("Company")
    s = s & " ## copy: tags=" & SKW_TagRows(c).Count & " " & Hidden169(c)
    c.Close 0
    TW_Clean = s & " ## props=[" & a & "] active=" & ActiveDocument.Name & " ## open: tags=" & SKW_TagRows(ActiveDocument).Count & " " & Hidden169(ActiveDocument)
End Function

' 1.70.0 (E23): a second clean copy with words not saved yet in the document. The first copy, worked in since, stays.
Public Function TW_CleanTwice(ByVal target As String) As String
    Dim s As String, c As Object, d As Object, nextOne As String, was As Boolean
    SKW_Quiet = True
    Set d = ActiveDocument
    was = d.Saved
    Set c = Documents.Open(FileName:=target, AddToRecentFiles:=False, Visible:=False)
    c.Content.InsertAfter "Kestrel work in the first copy."
    c.Close -1
    d.Activate
    d.Content.InsertAfter "Kestrel words not saved."
    s = Replace(SKW_MetadataCleanCopy(target), vbCr, " / ")
    d.Undo 1
    d.Saved = was
    nextOne = Left$(target, Len(target) - 5) & " (2).docx"
    Set c = Documents.Open(FileName:=target, ReadOnly:=True, AddToRecentFiles:=False, Visible:=False)
    s = s & " ## first: worked=" & (InStr(c.Content.Text, "Kestrel work in the first copy.") > 0)
    c.Close 0
    Set c = Documents.Open(FileName:=nextOne, ReadOnly:=True, AddToRecentFiles:=False, Visible:=False)
    s = s & " second: unsaved=" & (InStr(c.Content.Text, "Kestrel words not saved.") > 0) & " worked=" & (InStr(c.Content.Text, "Kestrel work in the first copy.") > 0)
    c.Close 0
    d.Activate
    TW_CleanTwice = s & " ## open: words=" & (InStr(d.Content.Text, "Kestrel words not saved.") > 0)
End Function

' 1.70.0 (E22): a font report with the app's own workbook (its tab is Fonts allowed). arg: "<workbook>|<report>"
Public Function TW_FontsWith(ByVal arg As String) As String
    Dim prev As String, prevE As String, p As Variant
    p = Split(arg, "|")
    prev = SKW_StandardsPath(): prevE = SKW_EffortStdPath()
    On Error GoTo Bad
    SKW_SetEffortStdPath ""
    SKW_SetStandardsPath CStr(p(0))
    TW_FontsWith = TW_Report(CStr(p(1)))
Bad:
    If Err.Number <> 0 Then TW_FontsWith = "ERROR " & Err.Description
    SKW_SetStandardsPath prev
    SKW_SetEffortStdPath prevE
End Function

' The hidden bookmarks of ours, counted, and whether Word's own is there.
Private Function Hidden169(ByVal d As Object) As String
    Dim st As Object, b As Object, n As Long, own As Boolean, was As Boolean
    was = d.Bookmarks.ShowHidden
    d.Bookmarks.ShowHidden = True
    For Each st In SKW_Stories(d)
        For Each b In st.Bookmarks
            If Left$(b.Name, 3) = "_SK" Then n = n + 1
            If b.Name = "_Ref690000001" Then own = True
        Next
    Next
    d.Bookmarks.ShowHidden = was
    Hidden169 = "sk=" & n & " ref=" & own
End Function

Public Function TW_Pdf(ByVal target As String) As String
    SKW_Quiet = True
    TW_Pdf = Replace(SKW_PDFWithBookmarks(target), vbCr, " / ") & " ## bytes=" & FileLen(target)
End Function

Public Function TW_RemoveUnused() As String
    SKW_Quiet = True
    TW_RemoveUnused = Replace(SKW_RemoveUnusedCustomStyles(), vbCr, " / ")
End Function

Public Function TW_StyleExists(ByVal nm As String) As String
    Dim st As Object
    On Error Resume Next
    Set st = ActiveDocument.Styles(nm)
    TW_StyleExists = Not st Is Nothing
End Function

' ---------------------------------------------------------------------
' 0.7.0: utilities
' ---------------------------------------------------------------------
Public Function TW_BuildLists() As String
    Dim d As Object, r As Object, a As Object, b As Object
    SKW_Quiet = True
    Set d = ActiveDocument
    Set a = AddPara(d, "Item A1")
    AddPara d, "Item A2"
    Set r = d.Range(FindText(d, "Item A1").Start, FindText(d, "Item A2").End)
    r.ListFormat.ApplyNumberDefault
    Set r = AddPara(d, "Between the lists.")
    r.ListFormat.RemoveNumbers
    AddPara d, "Item B1"
    AddPara d, "Item B2"
    Set r = d.Range(FindText(d, "Item B1").Start, FindText(d, "Item B2").End)
    r.ListFormat.ApplyNumberDefault
    Set r = AddPara(d, "After the lists.")
    r.ListFormat.RemoveNumbers
    ' A paragraph with two plain fields for the field tools.
    AddPara d, "Fields here: A and B end."
    Set r = FindText(d, "A and")
    r.MoveEnd wdCharacter, -4
    d.Fields.Add r, wdFieldEmpty, "QUOTE ""Alpha""", False
    Set r = FindText(d, "B end")
    r.MoveEnd wdCharacter, -4
    d.Fields.Add r, wdFieldEmpty, "QUOTE ""Bravo""", False
    TW_BuildLists = "B1=" & FindText(d, "Item B1").ListFormat.ListString
End Function

Public Function TW_Fields(ByVal what As String) As String
    Dim d As Object, r As Object, n0 As Long
    SKW_Quiet = True
    Set d = ActiveDocument
    Set r = FindText(d, "Fields here:").Paragraphs(1).Range
    r.Select
    n0 = r.Fields.Count
    TW_Fields = SKW_FieldsSelection(what) & " ## before=" & n0 & " after=" & r.Fields.Count & " text=" & SKW_Excerpt(r.Text, 60)
End Function

' Read in its own run: inside the run that changed them, Word still reports the old lock state.
Public Function TW_FieldLocks() As String
    Dim f As Object
    For Each f In FindText(ActiveDocument, "Fields here:").Paragraphs(1).Range.Fields
        TW_FieldLocks = TW_FieldLocks & IIf(f.Locked, "L", "u")
    Next
End Function

Public Function TW_Convert() As String
    Dim d As Object, r As Object
    SKW_Quiet = True
    Set d = ActiveDocument
    Set r = d.Range(FindText(d, "Typed bullet one").Paragraphs(1).Range.Start, FindText(d, "Typed letter one").Paragraphs(1).Range.End)
    r.Select
    TW_Convert = Replace(SKW_ConvertToTeamList(), vbCr, " / ") & " ## " & ParaInfo(d, "Typed bullet one") & " | " & ParaInfo(d, "Typed number one") & " | " & ParaInfo(d, "Typed letter one")
End Function

Private Function ParaInfo(ByVal d As Object, ByVal t As String) As String
    Dim p As Object
    Set p = FindText(d, t).Paragraphs(1)
    ParaInfo = SKW_ParaStyleName(p.Range) & ":" & Trim$(Replace(p.Range.Text, vbCr, "")) & ":" & p.Range.ListFormat.ListString
End Function

Public Function TW_Fit() As String
    SKW_Quiet = True
    ActiveDocument.Range(0, 0).Select
    TW_Fit = Replace(SKW_FitAllTables(), vbCr, " / ")
End Function

Public Function TW_TableWidth(ByVal i As String) As String
    TW_TableWidth = TableWidth(ActiveDocument.Tables(CLng(i)))
End Function

Private Function TableWidth(ByVal t As Object) As String
    Dim c As Object, w As Single
    For Each c In t.Range.Cells
        If c.RowIndex > 1 Then Exit For
        w = w + c.Width
    Next
    TableWidth = Format$(w / 72, "0.00")
End Function

Public Function TW_NextFinding() As String
    Dim s As String
    SKW_Quiet = True
    s = SKW_TableStandardsAudit()
    CloseReport
    s = s & " ## 1: " & SKW_GoToNextFinding() & " [sel=" & SKW_Excerpt(Selection.Text, 30) & "]"
    s = s & " ## 2: " & SKW_GoToNextFinding() & " [sel=" & SKW_Excerpt(Selection.Text, 30) & "]"
    TW_NextFinding = s
End Function

Public Function TW_Shortcuts() As String
    Dim s As String, kb As Object
    CustomizationContext = MacroContainer
    KeyBindings.Add KeyCategory:=wdKeyCategoryMacro, Command:="SafeUpdateAllFields", KeyCode:=BuildKeyCode(wdKeyControl, wdKeyAlt, wdKeyShift, wdKeyU)
    s = Replace(SKW_InstallToolShortcuts(), vbCr, " / ")
    CustomizationContext = MacroContainer
    Set kb = FindKey(BuildKeyCode(wdKeyControl, wdKeyAlt, wdKeyShift, wdKeyN))
    s = s & " ## N=" & kb.Command
    Set kb = FindKey(BuildKeyCode(wdKeyControl, wdKeyAlt, wdKeyShift, wdKeyU))
    TW_Shortcuts = s & " ## U=" & kb.Command
End Function

Public Function TW_InsertAcronyms() As String
    Dim d As Object, n As Long, s As String
    SKW_Quiet = True
    Set d = ActiveDocument
    AddPara d, "Acronym list goes here."
    FindText(d, "Acronym list goes here.").Select
    Selection.Collapse wdCollapseStart
    n = d.Tables.Count
    s = Replace(SKW_InsertAcronymList(True), vbCr, " / ")
    TW_InsertAcronyms = s & " ## tables+" & (d.Tables.Count - n) & IIf(d.Tables.Count > n, " cell=" & SKW_Excerpt(d.Tables(d.Tables.Count).Range.Text, 80), "")
End Function

Public Function TW_TableCount() As String
    TW_TableCount = ActiveDocument.Tables.Count
End Function

Public Function TW_Reset() As String
    Dim d As Object, s As String
    SKW_Quiet = True
    Set d = ActiveDocument
    FindText(d, "typed in Arial").Select
    Selection.Collapse wdCollapseStart
    s = Replace(SKW_ResetParagraphToStyle(), vbCr, " / ")
    TW_Reset = s & " ## font=" & FindText(d, "typed in Arial").Font.Name & " kept=" & FindText(d, "kept").Font.Bold
End Function

Public Function TW_FontName(ByVal t As String) As String
    TW_FontName = FindText(ActiveDocument, t).Font.Name
End Function

' ---------------------------------------------------------------------
' 0.8.0: PowerPoint. The test makes its own windowless deck and hands it to the
' tools directly (SKP_TestDeck), so a person's open decks are never touched.
' ---------------------------------------------------------------------

Public Function TW_MakeDeck(ByVal path As String) As String
    Dim p As Object, s As Object, tb As Object, w As Single
    Set mPP = CreateObject("PowerPoint.Application")
    mPPMine = (mPP.Presentations.Count = 0)
    Set p = mPP.Presentations.Add(0)
    ' 1: title and text, with notes
    Set s = p.Slides.Add(1, 2)
    s.Shapes(1).TextFrame.TextRange.Text = "Proposal overview"
    s.Shapes(2).TextFrame.TextRange.Text = "We utilize the Request for Proposal (RFP) process. The RFP date is TBD."
    s.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text = "Speaker note here."
    ' 2: same title, empty body
    Set s = p.Slides.Add(2, 2)
    s.Shapes(1).TextFrame.TextRange.Text = "Proposal overview"
    ' 3: blank: off-slide box, small Arial text, picture without alt text
    Set s = p.Slides.Add(3, 12)
    w = p.PageSetup.SlideWidth
    Set tb = s.Shapes.AddTextbox(1, w + 20, 50, 100, 40)
    tb.TextFrame.TextRange.Text = "Parked off the slide"
    Set tb = s.Shapes.AddTextbox(1, 50, 50, 300, 40)
    tb.TextFrame.TextRange.Text = "Tiny Arial footnote"
    tb.TextFrame.TextRange.Font.Name = "Arial"
    tb.TextFrame.TextRange.Font.Size = 8
    s.Shapes.AddPicture TinyBmp(), 0, -1, 100, 150, 50, 50
    ' 4: hidden slide with a title
    Set s = p.Slides.Add(4, 11)
    s.Shapes(1).TextFrame.TextRange.Text = "Hidden one"
    s.SlideShowTransition.Hidden = -1
    p.SaveAs path
    Set SKP_TestDeck = p
    TW_MakeDeck = "slides=" & p.Slides.Count & " mine=" & mPPMine
End Function

Public Function TW_Deck(ByVal fn As String) As String
    Dim s As String
    SKW_Quiet = True
    s = Application.Run(fn) & " ## " & ReportText()
    CloseReport
    TW_Deck = s
End Function

Public Function TW_DeckCopy(ByVal target As String) As String
    Dim s As String, c As Object, n As Long
    s = Replace(SKP_DeckDeliveryCopy(target), vbCr, " / ")
    Set c = mPP.Presentations.Open(target, -1, 0, 0)
    n = c.Slides.Count
    c.Close
    TW_DeckCopy = s & " ## copySlides=" & n & " openSlides=" & SKP_TestDeck.Slides.Count
End Function

Public Function TW_CloseDeck() As String
    On Error Resume Next
    SKP_TwForget                                           ' held, PowerPoint quits only when the next deck is opened, and takes it along
    SKP_TestDeck.Close
    Set SKP_TestDeck = Nothing
    If mPPMine And mPP.Presentations.Count = 0 Then mPP.Quit
    Set mPP = Nothing
    TW_CloseDeck = "closed"
End Function

Public Function TW_NoDeck() As String
    Dim keep As Object
    Set keep = SKP_TestDeck
    Set SKP_TestDeck = Nothing
    TW_NoDeck = "quiet entry: " & IIf(GetSetting("Stationkeeper Tools", "Run", "quiet", "") = "1", "flag", "noflag")
    Set SKP_TestDeck = keep
End Function

' ---------------------------------------------------------------------
' 0.9.0: Excel. The test makes its own hidden workbook and hands it to the
' tools directly (SKX_TestBook), so a person's open workbooks are never touched.
' ---------------------------------------------------------------------

Public Function TW_MakeBook(ByVal path As String) As String
    Dim wb As Object, ws As Object
    Set mXL = CreateObject("Excel.Application")
    mXL.Visible = False
    mXL.DisplayAlerts = False
    Set wb = mXL.Workbooks.Add
    Do While wb.Worksheets.Count < 3
        wb.Worksheets.Add After:=wb.Worksheets(wb.Worksheets.Count)
    Loop
    Set ws = wb.Worksheets(1)
    ws.Name = "Pricing"
    ws.Range("A1").Value = "Item"
    ws.Range("B1").Formula = "=1/0"
    ws.Range("B2").Formula = "=NA()"
    ws.Range("A2").Value = "We utilize the Request for Proposal (RFP) rates."
    ws.Range("A3").Value = "Rate TBD"
    ws.Range("A4").Value = "Arial cell"
    ws.Range("A4").Font.Name = "Arial"
    ws.Range("A1").AddComment "Check this"
    ws.Range("A10:B10").Merge
    ws.Range("A10").Value = "Merged heading"
    ws.Rows(6).Hidden = True
    wb.Names.Add Name:="BadName", RefersTo:="=#REF!"
    wb.Worksheets(2).Name = "Notes"
    wb.Worksheets(3).Name = "Secret"
    wb.Worksheets(3).Visible = 0
    wb.SaveAs path, 51
    Set SKX_TestBook = wb
    TW_MakeBook = "sheets=" & wb.Worksheets.Count
End Function

Public Function TW_Book(ByVal fn As String) As String
    Dim s As String
    SKW_Quiet = True
    s = Application.Run(fn) & " ## " & ReportText()
    CloseReport
    TW_Book = s
End Function

Public Function TW_BookCopy(ByVal target As String) As String
    Dim s As String, c As Object, n As Long
    s = Replace(SKX_BookDeliveryCopy(target), vbCr, " / ")
    Set c = mXL.Workbooks.Open(target, 0, True)
    n = c.Worksheets("Pricing").Comments.Count
    c.Close False
    TW_BookCopy = s & " ## copyComments=" & n & " openComments=" & SKX_TestBook.Worksheets("Pricing").Comments.Count
End Function

Public Function TW_CloseBook() As String
    On Error Resume Next
    SKX_TestBook.Close False
    Set SKX_TestBook = Nothing
    mXL.Quit
    Set mXL = Nothing
    TW_CloseBook = "closed"
End Function

' ---------------------------------------------------------------------
' 1.0.0: the rules the tools use once an effort is linked.
' ---------------------------------------------------------------------
Public Function TW_Rules() As String
    Dim s As String, v As Variant, b As String, c As Collection
    SKW_Quiet = True
    SKW_ForgetEffort
    For Each v In SKW_Column("Banned phrases", "Phrase")
        b = b & IIf(Len(b) > 0, ",", "") & v
    Next
    Set c = SKW_Column("Dictionaries", "Path")
    s = "note=" & SKW_StdNote() & " | caption=" & SKW_Setting("CaptionStyle", "") & " | table=" & SKW_Setting("TableLabel", "") & _
        " | firstrow=" & SKW_Setting("CaptionInFirstRow", "") & " | banned=" & b & " | placeholders=" & SKW_Placeholders().Count & _
        " | acronyms=" & SKW_AcronymList().Count & " | source=" & SKW_Setting("StyleSource", "")
    If c.Count > 0 Then s = s & " | dic=" & c(1) Else s = s & " | dic="
    TW_Rules = s
End Function

' The local copy: which revision folders exist.
Public Function TW_Cache() As String
    Dim fso As Object, f As Object, s As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(SKW_CacheDir()) Then TW_Cache = "no cache": Exit Function
    For Each f In fso.GetFolder(SKW_CacheDir()).SubFolders
        s = s & " " & f.Name
    Next
    TW_Cache = "folders:" & s & " | root=" & Mid$(SKW_CacheRoot(), InStrRev(SKW_CacheRoot(), "\") + 1)
End Function

' Banned Phrases Review on a fresh document: the effort's phrase is caught, the workbook's is not.
Public Function TW_EffortBanned() As String
    Dim d As Object, s As String
    SKW_Quiet = True
    SKW_ForgetEffort
    Set d = Documents.Add
    d.Content.Text = "We leverage tools and utilize them."
    d.Range(0, 0).Select
    s = Replace(SKW_BannedPhrasesReview(), vbCr, " / ")
    s = s & " ## text=" & Trim$(Replace(d.Content.Text, vbCr, ""))
    If d.Comments.Count > 0 Then s = s & " ## comment=" & d.Comments(1).Range.Text
    d.Range(0, 0).Select
    SKW_SectionMap
    s = s & " ## report=" & Left$(ReportText(), 300)
    CloseReport
    d.Close SaveChanges:=0
    TW_EffortBanned = s
End Function

Public Function TW_RenameFolder(ByVal arg As String) As String
    Dim a As Variant
    a = Split(arg, "|")
    Name a(0) As a(1)
    SKW_ForgetEffort
    TW_RenameFolder = "renamed"
End Function

' ---------------------------------------------------------------------
' 1.4.0: PowerPoint batch 2. A deck with a pasted-in foreign master, a
' "1_" copy layout, a banned phrase, a font not allowed, a typed slide
' number, a slide covering the logo and the number, and pictures.
' arg = "<deck path>|<template path>"
' ---------------------------------------------------------------------
Public Function TW_MakeDeck2(ByVal arg As String) As String
    Dim a As Variant, t As Object, p As Object, s As Object, d2 As Object, lay As Object, sh As Object, num As Object, w As Single, h As Single
    Dim extra As String
    a = Split(arg, "|")
    Set mPP = CreateObject("PowerPoint.Application")
    mPPMine = (mPP.Presentations.Count = 0)
    ' The team template: a plain deck saved as .potx.
    Set t = mPP.Presentations.Add(0)
    t.Slides.Add 1, 1
    t.SaveAs CStr(a(1)), 26
    t.Close
    Set p = mPP.Presentations.Add(0)
    w = p.PageSetup.SlideWidth: h = p.PageSetup.SlideHeight
    ' 1: title slide
    Set s = p.Slides.Add(1, 1)
    s.Shapes(1).TextFrame.TextRange.Text = "Proposal kickoff"
    ' 2: title and content: banned phrase twice, a font not allowed, a typed number, two pictures
    Set s = p.Slides.AddSlide(2, p.Designs(1).SlideMaster.CustomLayouts(2))
    s.Shapes(1).TextFrame.TextRange.Text = "Approach"
    s.Shapes(2).TextFrame.TextRange.Text = "We utilize proven tools. Utilize them well."
    s.Shapes(2).TextFrame.TextRange.Paragraphs(1).Font.Name = "Comic Sans MS"
    Set sh = s.Shapes.AddTextbox(1, w - 60, h - 40, 40, 24)
    sh.TextFrame.TextRange.Text = "2"
    Set sh = s.Shapes.AddPicture(TinyBmp(), 0, -1, 40, 300, 60, 60)
    sh.AlternativeText = "Rocket on the pad"
    s.Shapes.AddPicture TinyBmp(), 0, -1, 120, 300, 60, 60
    ' 3: a slide pasted in with its own master (Keep Source Formatting)
    Set d2 = p.Designs.Add("Foreign Theme")
    If SKP_AllowedFonts().Count > 0 Then ThemeTo p, SKP_AllowedFonts()(1)   ' 1.73.0: whatever this PC's own default theme is
    Set s = p.Slides.AddSlide(3, d2.SlideMaster.CustomLayouts(2))
    s.Shapes(1).TextFrame.TextRange.Text = "Foreign slide"
    ' 4: a slide on a "1_" copy of a template layout
    Set lay = p.Designs(1).SlideMaster.CustomLayouts(2).Duplicate
    Set s = p.Slides.AddSlide(4, lay)
    s.Shapes(1).TextFrame.TextRange.Text = "Copied layout slide"
    ' 5: title only, with a box over the master's logo and the slide number place
    Set sh = p.Designs(1).SlideMaster.Shapes.AddShape(1, 10, h - 50, 80, 40)
    sh.Name = "Team Logo"
    Set s = p.Slides.Add(5, 11)
    s.Shapes(1).TextFrame.TextRange.Text = "Covered"
    Set num = Nothing
    For Each sh In s.CustomLayout.Shapes
        If sh.Type = 14 Then
            If sh.PlaceholderFormat.Type = 13 Then Set num = sh
        End If
    Next
    Set sh = s.Shapes.AddShape(1, 0, h - 60, w, 60)
    sh.Name = "Wide band"
    ' A linked picture (kept in the file too).
    extra = "none"
    On Error Resume Next
    s.Shapes.AddPicture TinyBmp(), -1, -1, 600, 200, 60, 60
    If Err.Number = 0 Then extra = "Linked picture"
    On Error GoTo 0
    p.SaveAs CStr(a(0))
    Set SKP_TestDeck = p
    SKP_TestTemplate = CStr(a(1))
    TW_MakeDeck2 = "slides=" & p.Slides.Count & " designs=" & p.Designs.Count & " numberOnLayout=" & (Not num Is Nothing) & " media5=" & extra
End Function

' Runs a fixer with a target path. arg = "<function>|<target>"
Public Function TW_Fix(ByVal arg As String) As String
    Dim a As Variant, s As String
    a = Split(arg, "|")
    SKW_Quiet = True
    s = Replace(Application.Run(CStr(a(0)), CStr(a(1))), vbCr, " / ") & " ## " & ReportText()
    CloseReport
    TW_Fix = s
End Function

' What a saved copy holds: masters, layouts in use, each slide's layout, number, comments; fonts and text on slide 2.
Public Function TW_Inspect(ByVal path As String) As String
    Dim c As Object
    Set c = mPP.Presentations.Open(path, -1, 0, 0)
    TW_Inspect = InspectDeck(c)
    c.Close
End Function

' The same, for the open test deck (left open).
Public Function TW_InspectOpen() As String
    TW_InspectOpen = InspectDeck(SKP_TestDeck)
End Function

Private Function InspectDeck(ByVal c As Object) As String
    Dim s As String, sld As Object, sh As Object, f As Object, rn As Object, hasNum As Boolean, nMark As Long, d As Object, lay As Object, n As Long
    s = "designs=" & c.Designs.Count & " layouts:"
    For Each d In c.Designs
        For Each lay In d.SlideMaster.CustomLayouts
            n = n + 1
            If Left$(lay.Name, 2) = "1_" Then s = s & " [" & lay.Name & "]"
        Next
    Next
    s = s & " total=" & n & " | slides:"
    Set f = CreateObject("Scripting.Dictionary")
    For Each sld In c.Slides
        hasNum = False
        For Each sh In sld.Shapes
            If sh.Type = 14 Then
                If sh.PlaceholderFormat.Type = 13 Then hasNum = True
            End If
            If Left$(sh.Name, 11) = "SK overlap " Then nMark = nMark + 1
        Next
        s = s & " " & sld.SlideIndex & ":" & sld.CustomLayout.Name & ":num=" & IIf(hasNum, 1, 0) & ":com=" & sld.Comments.Count
        If sld.SlideIndex = 2 Then
            For Each rn In sld.Shapes(2).TextFrame.TextRange.Runs
                f(rn.Font.Name) = True
            Next
        End If
    Next
    s = s & " | marks=" & nMark & " | fonts2=" & Join(f.Keys, ",") & " | text2=" & Replace(c.Slides(2).Shapes(2).TextFrame.TextRange.Text, vbCr, " / ")
    s = s & " | typed2=" & TypedTwo(c.Slides(2))
    If c.Slides(2).Comments.Count > 0 Then s = s & " | comment2=" & c.Slides(2).Comments(1).Text
    InspectDeck = s
End Function

Private Function TypedTwo(ByVal sld As Object) As Long
    Dim sh As Object
    For Each sh In sld.Shapes
        If sh.Type = 17 Then
            If Trim$(sh.TextFrame.TextRange.Text) = "2" Then TypedTwo = TypedTwo + 1
        End If
    Next
End Function

' The media list form on the test deck: the list, a rename, naming from alt text, and the deck's names after.
Public Function TW_Media() As String
    Dim s As String, sh As Object
    SKW_Quiet = True
    Load frmSKPMedia
    s = "list: " & frmSKPMedia.TestList("All media")
    s = s & " || noalt: " & frmSKPMedia.TestList("No alt text")
    s = s & " || nameall: " & frmSKPMedia.TestNameAll()
    s = s & " || rename: " & frmSKPMedia.TestRename(1, "Second photo")
    s = s & " || dup: " & frmSKPMedia.TestRename(0, "Second photo")
    Unload frmSKPMedia
    s = s & " || deck2:"
    For Each sh In SKP_TestDeck.Slides(2).Shapes
        s = s & " [" & sh.Name & "]"
    Next
    TW_Media = s
End Function

' File names without and with their extension.
Public Function TW_Names() As String
    TW_Names = SKW_Stem("Deck 1.4.pptx") & "|" & SKW_Ext("Book.xlsx") & "|" & SKW_Stem("C:\a.b\Deck") & "|" & SKW_Stem(".hidden") & "|" & SKW_Ext("Deck")
End Function

' ---------------------------------------------------------------------
' 1.5.0: PowerPoint batch 3
' ---------------------------------------------------------------------
' A 24-bit bitmap w x h pixels at 72 dpi (one point a pixel), in TEMP.
Private Function BigBmp(ByVal w As Long, ByVal h As Long) As String
    Dim p As String, f As Integer, b() As Byte, rowLen As Long, size As Long, i As Long
    p = Environ$("TEMP") & "\skw_test_" & w & "x" & h & ".bmp"
    rowLen = ((w * 3 + 3) \ 4) * 4
    size = 54 + rowLen * h
    ReDim b(0 To size - 1)
    b(0) = 66: b(1) = 77
    PutLong b, 2, size: PutLong b, 10, 54: PutLong b, 14, 40: PutLong b, 18, w: PutLong b, 22, h
    b(26) = 1: b(28) = 24
    PutLong b, 34, rowLen * h: PutLong b, 38, 2835: PutLong b, 42, 2835
    For i = 54 To size - 1
        b(i) = (i * 7) Mod 256
    Next
    f = FreeFile
    Open p For Binary Access Write As #f
    Put #f, 1, b
    Close #f
    BigBmp = p
End Function

Private Sub PutLong(ByRef b() As Byte, ByVal at As Long, ByVal v As Long)
    b(at) = v And &HFF&: b(at + 1) = (v \ &H100&) And &HFF&: b(at + 2) = (v \ &H10000) And &HFF&: b(at + 3) = (v \ &H1000000) And &HFF&
End Sub

' Sets a team setting in the standards read into memory (not the workbook). Returns what SKW_Setting now reads.
Public Function TW_SetSetting(ByVal arg As String) As String
    Dim a As Variant, r As Object, rs As Collection
    a = Split(arg, "|")
    Set rs = SKW_Rows("Settings")
    For Each r In rs
        If LCase$(r("setting")) = LCase$(CStr(a(0))) Then
            r("value") = CStr(a(1))
            TW_SetSetting = SKW_Setting(CStr(a(0)), "?")
            Exit Function
        End If
    Next
    Set r = CreateObject("Scripting.Dictionary")
    r("setting") = CStr(a(0)): r("value") = CStr(a(1))
    rs.Add r
    TW_SetSetting = SKW_Setting(CStr(a(0)), "?")
End Function

' Deck 1.5: an acronym in a title and in the body, a moved and shrunk title, a French paragraph, an off-theme
' color, an overflowing text box, a wrong footer, a stretched and a cropped picture, a local hyperlink and a
' web one, a table in another style with no header row, and a CUI marking on slide 4 only.
Public Function TW_MakeDeck3(ByVal path As String) As String
    Dim p As Object, s As Object, sh As Object, tb As Object, bmp As String, w As Single, h As Single
    Set mPP = CreateObject("PowerPoint.Application")
    mPPMine = (mPP.Presentations.Count = 0)
    Set p = mPP.Presentations.Add(0)
    w = p.PageSetup.SlideWidth: h = p.PageSetup.SlideHeight
    ' 1: title slide; RFP only in the title
    Set s = p.Slides.AddSlide(1, p.Designs(1).SlideMaster.CustomLayouts(1))
    s.Shapes(1).TextFrame.TextRange.Text = "Approach for the RFP"
    ' 2: title moved and shrunk; body with RFP, a French paragraph and an off-theme color; overflow; wrong footer
    Set s = p.Slides.AddSlide(2, p.Designs(1).SlideMaster.CustomLayouts(2))
    s.Shapes(1).TextFrame.TextRange.Text = "Overview"
    s.Shapes(1).Top = s.Shapes(1).Top + 30
    s.Shapes(1).TextFrame.TextRange.Font.Size = 20
    s.Shapes(2).TextFrame.TextRange.Text = "We answer the RFP in full." & vbCr & "Bonjour tout le monde."
    s.Shapes(2).TextFrame.TextRange.Paragraphs(1).Font.Color.RGB = RGB(&H12, &H34, &H56)
    s.Shapes(2).TextFrame.TextRange.Paragraphs(2).LanguageID = 1036
    Set tb = s.Shapes.AddTextbox(1, 40, 420, 220, 30)
    tb.Name = "Tight box"
    tb.TextFrame.AutoSize = 0
    tb.TextFrame.WordWrap = -1
    tb.TextFrame.TextRange.Text = "This text is far too long for its small box." & vbCr & "A second line." & vbCr & "A third line." & vbCr & "A fourth line."
    tb.Height = 30
    s.HeadersFooters.Footer.Visible = -1
    s.HeadersFooters.Footer.Text = "Draft"
    ' 3: pictures, links, tables
    Set s = p.Slides.AddSlide(3, p.Designs(1).SlideMaster.CustomLayouts(6))
    s.Shapes(1).TextFrame.TextRange.Text = "Evidence"
    bmp = BigBmp(100, 50)
    Set sh = s.Shapes.AddPicture(bmp, 0, -1, 40, 150)
    sh.Name = "Stretched photo"
    sh.LockAspectRatio = 0
    sh.Width = 200: sh.Height = 50
    Set sh = s.Shapes.AddPicture(bmp, 0, -1, 300, 150)
    sh.Name = "Cropped photo"
    sh.PictureFormat.CropRight = 20
    Set tb = s.Shapes.AddTextbox(1, 40, 260, 300, 30)
    tb.Name = "Local link"
    tb.TextFrame.TextRange.Text = "See the plan"
    tb.TextFrame.TextRange.ActionSettings(1).Hyperlink.Address = "C:\Users\nobody\Secret plan.docx"
    Set tb = s.Shapes.AddTextbox(1, 40, 300, 300, 30)
    tb.Name = "Web link"
    tb.TextFrame.TextRange.Text = "Our site"
    tb.TextFrame.TextRange.ActionSettings(1).Hyperlink.Address = "https://example.com/"
    Set sh = s.Shapes.AddTable(2, 2, 450, 150, 200, 60)
    sh.Name = "Team table"
    Set sh = s.Shapes.AddTable(2, 2, 450, 260, 200, 60)
    sh.Name = "Odd table"
    sh.Table.ApplyStyle "{2D5ABB26-0587-4C30-8999-92F81FD0307C}", False
    sh.Table.FirstRow = False
    ' 4: the marking
    Set s = p.Slides.AddSlide(4, p.Designs(1).SlideMaster.CustomLayouts(2))
    s.Shapes(1).TextFrame.TextRange.Text = "Close"
    s.Shapes(2).TextFrame.TextRange.Text = "Thank you."
    Set tb = s.Shapes.AddTextbox(1, 10, 5, 100, 20)
    tb.TextFrame.TextRange.Text = "CUI"
    p.SaveAs path
    Set SKP_TestDeck = p
    SKP_TestTemplate = ""
    TW_MakeDeck3 = "slides=" & p.Slides.Count & " shapes3=" & p.Slides(3).Shapes.Count & " bmp=" & Len(Dir$(bmp))
End Function

' What a 1.5.0 fixed copy holds.
Public Function TW_Inspect3(ByVal path As String) As String
    Dim c As Object, s As String, sld As Object, sh As Object, lt As Object, ft As String, ph As Object
    Set c = mPP.Presentations.Open(path, -1, 0, 0)
    Set sld = c.Slides(2)
    s = "body2=" & Replace(sld.Shapes(2).TextFrame.TextRange.Text, vbCr, " / ")
    s = s & " | lang2=" & sld.Shapes(2).TextFrame.TextRange.Paragraphs(2).LanguageID
    For Each lt In sld.CustomLayout.Shapes
        If lt.Type = 14 Then
            If lt.PlaceholderFormat.Type = 1 Then s = s & " | titleDy=" & Format$(sld.Shapes(1).Top - lt.Top, "0") & " titleSize=" & sld.Shapes(1).TextFrame.TextRange.Characters(1, 1).Font.Size
        End If
    Next
    s = s & " | com2=" & sld.Comments.Count
    s = s & " | footers="
    For Each sld In c.Slides
        ft = "-"
        For Each ph In sld.Shapes
            If ph.Type = 14 Then
                If ph.PlaceholderFormat.Type = 15 Then ft = ph.TextFrame.TextRange.Text
            End If
        Next
        s = s & "[" & ft & "]"
    Next
    Set sld = c.Slides(3)
    s = s & " | pic=" & Format$(sld.Shapes("Stretched photo").Width, "0") & "x" & Format$(sld.Shapes("Stretched photo").Height, "0")
    s = s & " | tables=" & sld.Shapes("Team table").Table.Style.Id & "," & sld.Shapes("Odd table").Table.Style.Id
    On Error Resume Next
    s = s & " | deflang=" & c.DefaultLanguageID
    c.Close
    TW_Inspect3 = s
End Function

' 1.6.0: the Stationkeeper look on the Deck Media List (on the open test deck).
Public Function TW_MediaBrand() As String
    SKW_Quiet = True
    Load frmSKPMedia
    TW_MediaBrand = frmSKPMedia.TestBrand()
    Unload frmSKPMedia
End Function

' ---------------------------------------------------------------------
' 1.7.0: sets, one tool for a check and its fix
' ---------------------------------------------------------------------
' Runs a tool the way the menu does (its macro, not its function) and returns the findings and the report.
Public Function TW_Entry(ByVal macro As String) As String
    Dim s As String
    SKW_Quiet = True
    Application.Run macro
    s = "rows=" & SKW_LastRows & " ## " & ReportText()
    CloseReport
    TW_Entry = s
End Function

' Runs a check and returns what its fix could put right.
Public Function TW_Fixable(ByVal fn As String) As String
    SKW_Quiet = True
    SKW_Fixable = -1
    Application.Run fn
    CloseReport
    TW_Fixable = fn & "=" & SKW_Fixable
End Function

' The offer after a check is never made while tests run, and not when nothing can be fixed.
Public Function TW_Offer() As String
    SKW_Quiet = True
    SKW_Fixable = 3
    TW_Offer = "quiet=" & SKW_OfferFix("3 found.", "The fix does it.")
End Function

' ---------------------------------------------------------------------
' 1.8.0: table roles
' ---------------------------------------------------------------------
Private Sub FillRow(ByVal t As Object, ByVal r As Long, ByVal a As String, ByVal b As String, ByVal c As String, ByVal e As String)
    t.Cell(r, 1).Range.Text = a
    t.Cell(r, 2).Range.Text = b
    t.Cell(r, 3).Range.Text = c
    t.Cell(r, 4).Range.Text = e
End Sub

' A saved document with three fictional tables: one with a caption row, dividers and a total row; one marked skip; one plain.
Public Function TW_BuildRoles(ByVal savePath As String) As String
    Dim d As Object, t As Object, rg As Object
    SKW_Quiet = True
    ' Based on this template, so its macros stay in reach while the new document is the active one.
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Delete
    d.ActiveWindow.View.ShowFieldCodes = False
    d.Content.InsertAfter "Before the first table." & vbCr
    Set t = d.Tables.Add(AtEnd(d), 8, 4)
    FillRow t, 2, "Item", "Description", "FY26", "FY27"
    FillRow t, 4, "Engineer", "Designs the ground segment and writes the interface documents for the station", "$1,200", "(300)"
    FillRow t, 5, "Tech", "Two words", "45%", "-"
    FillRow t, 7, "Antenna", "Long text of more than three words here", "2,500.50", "N/A"
    FillRow t, 8, "Total", "", "$3,745", "1,000"
    t.Rows(6).Cells.Merge
    t.Cell(6, 1).Range.Text = "Materials"
    t.Rows(3).Cells.Merge
    t.Cell(3, 1).Range.Text = "Labor"
    t.Rows(1).Cells.Merge
    t.Cell(1, 1).Range.Text = "Table "
    Set rg = t.Cell(1, 1).Range
    rg.MoveEnd wdCharacter, -1
    rg.Collapse 0
    d.Fields.Add rg, wdFieldEmpty, "SEQ Table \* ARABIC", False
    Set rg = t.Cell(1, 1).Range
    rg.MoveEnd wdCharacter, -1
    rg.InsertAfter ". Costs by year"
    d.Content.InsertParagraphAfter
    d.Content.InsertAfter "Between." & vbCr
    Set t = d.Tables.Add(AtEnd(d), 2, 2)
    t.Cell(1, 1).Range.Text = "Leave me"
    t.Cell(2, 2).Range.Text = "500"
    t.Descr = "skip"
    d.Content.InsertParagraphAfter
    d.Content.InsertAfter "Between again." & vbCr
    Set t = d.Tables.Add(AtEnd(d), 3, 2)
    t.Cell(1, 1).Range.Text = "Name": t.Cell(1, 2).Range.Text = "Count"
    t.Cell(2, 1).Range.Text = "Alpha": t.Cell(2, 2).Range.Text = "12"
    t.Cell(3, 1).Range.Text = "Subtotal": t.Cell(3, 2).Range.Text = "12"
    d.Content.InsertParagraphAfter
    d.SaveAs2 FileName:=savePath, FileFormat:=wdFormatXMLDocument
    d.Range(0, 0).Select
    TW_BuildRoles = "saved=" & d.Name & " tables=" & d.Tables.Count & " fields=" & d.Tables(1).Range.Fields.Count & " cap=" & _
        Replace(Replace(d.Tables(1).Cell(1, 1).Range.Text, Chr(13) & Chr(7), ""), vbCr, "")
End Function

Private Function RolesDoc() As Object
    Dim d As Object
    For Each d In Documents
        If d.Name = "Roles 1.8.docx" Then Set RolesDoc = d
    Next
    RolesDoc.Activate
End Function

Public Function TW_RolesCheck() As String
    Dim s As String
    SKW_Quiet = True
    RolesDoc
    SKW_Fixable = -1
    s = SKW_TableRolesCheck() & " ## fixable=" & SKW_Fixable & " ## " & ReportText()
    CloseReport
    TW_RolesCheck = s
End Function

Private Function CellState(ByVal t As Object, ByVal r As Long, ByVal c As Long) As String
    With t.Cell(r, c)
        CellState = r & "." & c & "=" & .Range.ParagraphFormat.Alignment & "/" & .VerticalAlignment & "/" & IIf(.Range.Font.Bold = True, "B", "n")
    End With
End Function

Private Function RolesState(ByVal d As Object) As String
    Dim t As Object, s As String, h As String
    Set t = d.Tables(1)
    On Error Resume Next
    h = "?"
    h = IIf(d.Range(t.Cell(1, 1).Range.Start, t.Cell(2, 4).Range.End).Rows.HeadingFormat = True, "Y", "N")
    On Error GoTo 0
    s = CellState(t, 2, 1) & " " & CellState(t, 3, 1) & " " & CellState(t, 4, 1) & " " & CellState(t, 4, 2) & " " & CellState(t, 4, 3) & " " & _
        CellState(t, 5, 4) & " " & CellState(t, 7, 4) & " " & CellState(t, 8, 1) & " " & CellState(t, 8, 3) & " head=" & h & _
        " fields=" & t.Range.Fields.Count & " cap=" & Replace(Replace(t.Cell(1, 1).Range.Text, Chr(13) & Chr(7), ""), vbCr, "")
    s = s & " ## skip " & CellState(d.Tables(2), 2, 2) & " ## plain " & CellState(d.Tables(3), 1, 1) & " " & CellState(d.Tables(3), 2, 2) & " " & _
        CellState(d.Tables(3), 3, 1) & " " & CellState(d.Tables(3), 3, 2)
    RolesState = s
End Function

' Styles a copy, then reads the copy and the document it came from.
Public Function TW_RolesFix(ByVal target As String) As String
    Dim src As Object, s As String, c As Object
    SKW_Quiet = True
    Set src = RolesDoc()
    s = Replace(SKW_TableRolesFixCopy(target), vbCr, " / ")
    Set c = ActiveDocument
    s = s & " ## same=" & (c.FullName = src.FullName) & " ## COPY " & RolesState(c) & " ## SOURCE " & RolesState(src)
    If c.FullName <> src.FullName Then c.Close SaveChanges:=0
    src.Activate
    TW_RolesFix = s
End Function

' Styles the plain table where it is.
Public Function TW_RolesHere() As String
    Dim d As Object
    SKW_Quiet = True
    Set d = RolesDoc()
    d.Tables(3).Cell(2, 1).Range.Select
    Selection.Collapse
    TW_RolesHere = Replace(SKW_ApplyTableRolesHere(), vbCr, " / ")
End Function

Public Function TW_RolesHereState() As String
    Dim d As Object
    Set d = RolesDoc()
    TW_RolesHereState = CellState(d.Tables(3), 1, 1) & " " & CellState(d.Tables(3), 2, 2) & " " & CellState(d.Tables(3), 3, 1) & " " & CellState(d.Tables(3), 3, 2)
End Function

Public Function TW_RolesClose() As String
    RolesDoc().Close SaveChanges:=0
    TW_RolesClose = "closed"
End Function

' The roles as the tools read them now: one line per role.
Public Function TW_RolesRead() As String
    Dim r As Object, k As Variant, s As String
    Set r = SKW_TableRoles("Standard")
    For Each k In r.Keys
        s = s & k & "=" & r(k)("paragraph style") & "," & r(k)("align") & "," & r(k)("vertical") & "," & r(k)("bold") & "," & r(k)("recognize") & " | "
    Next
    TW_RolesRead = "app=" & SKW_AppStandards() & " ## " & s
End Function

' The tab stops a person set (not Word's default ones), as positions in points.
Private Function CustomTabs(ByVal ts As Object) As String
    Dim t As Object, s As String, n As Long
    For Each t In ts
        If t.CustomTab Then n = n + 1: s = s & "," & Format$(t.Position, "0")
    Next
    CustomTabs = n & "@" & Mid$(s, 2)
End Function

' 1.9.1: the app's workbook with the macros' own rows (number, short, keep, figure caption) and columns
' (Recognize, Tab stops) on its Table looks sheet. Styles a copy of the roles document from it.
Public Function TW_MacroLooks(ByVal path As String) As String
    Dim prev As String, d As Object, c As Object, t As Object, s As String, rg As Object
    SKW_Quiet = True
    prev = SKW_StandardsPath()
    SKW_SetStandardsPath path
    Set d = RolesDoc()
    Set rg = d.Tables(1).Cell(4, 2).Range
    rg.MoveEnd wdCharacter, -1
    rg.InsertAfter vbCr & "A bullet inside the cell"
    d.Tables(1).Cell(4, 2).Range.Paragraphs(2).Style = d.Styles("List Bullet")
    d.Tables(1).Rows.Add
    d.Tables(1).Rows(9).Cells.Merge
    d.Tables(1).Cell(9, 1).Range.Text = "Note: fictional figures."
    d.Paragraphs(d.Paragraphs.Count).Range.InsertBefore "Figure 1" & vbTab & "A caption outside a table"
    d.Paragraphs(d.Paragraphs.Count).Style = d.Styles("Caption")
    d.Save
    s = "app=" & SKW_AppStandards() & " ## " & Replace(SKW_TableRolesFixCopy(""), vbCr, " / ")
    Set c = ActiveDocument
    Set t = c.Tables(1)
    s = s & " ## same=" & (c.FullName = d.FullName) & " " & CellState(t, 4, 1) & " " & CellState(t, 4, 3) & " " & CellState(t, 5, 4) & _
        " p1=" & t.Cell(4, 2).Range.Paragraphs(1).Style.NameLocal & " p2=" & t.Cell(4, 2).Range.Paragraphs(2).Style.NameLocal & _
        " note=" & t.Cell(9, 1).Range.Paragraphs(1).Style.NameLocal
    With t.Cell(1, 1).Range.ParagraphFormat
        s = s & " cap tabs=" & CustomTabs(.TabStops)
    End With
    With c.Paragraphs(c.Paragraphs.Count).Range.ParagraphFormat
        s = s & " ## fig align=" & .Alignment & " tabs=" & CustomTabs(.TabStops)
    End With
    If c.FullName <> d.FullName Then c.Close SaveChanges:=0
    SKW_SetStandardsPath prev
    d.Activate
    TW_MacroLooks = s
End Function

' 1.9.1: an effort is linked and publishes table types in the older shape. The looks and the table types
' still come from the Global Standards workbook, and the report says the effort may differ.
Public Function TW_EffortTables(ByVal path As String) As String
    Dim prev As String, s As String
    SKW_Quiet = True
    prev = SKW_StandardsPath()
    SKW_SetStandardsPath path
    SKW_ForgetEffort
    s = "linked=" & SKW_Effort()("ok") & " effort types=" & SKW_FromEffort("Table types") & " app=" & SKW_AppStandards() & _
        " types=" & SKW_TableTypes().Count & " first=" & SKW_TableTypes()(1)("type") & " ## " & SKW_TableRolesSource()
    SKW_SetStandardsPath prev
    SKW_ForgetEffort
    TW_EffortTables = s
End Function

' ---------------------------------------------------------------------
' 1.8.1: the progress window
' ---------------------------------------------------------------------
Private Sub WaitSecs(ByVal secs As Single)
    Dim t As Single
    t = Timer
    Do While Timer - t < secs And Timer >= t
    Loop
End Sub

' Runs a counted loop the way a tool does and reads the window at three points.
Public Function TW_Progress() As String
    Dim i As Long, s As String, msg As String
    SKW_Quiet = True
    SKW_ProgressForce = True
    RolesDoc
    msg = SKW_Begin("progress test", False)
    SKW_Steps 200, "Paragraph"
    For i = 1 To 99
        SKW_Step
    Next
    s = "first: " & SKW_ProgressProbe()
    WaitSecs 0.4
    SKW_Step
    s = s & " ## half: " & SKW_ProgressProbe()
    WaitSecs 0.4
    SKW_Status "Reading table 3 of 4..."
    s = s & " ## status: " & SKW_ProgressProbe() & " ## line: " & SKW_ProgressLine
    SKW_Status "Saving"
    s = s & " ## phase: " & SKW_ProgressProbe()
    SKW_Finish
    s = s & " ## after: " & SKW_ProgressProbe()
    SKW_ProgressForce = False
    TW_Progress = s
End Function

' A set shows how far the whole set is, not only the check running.
Public Function TW_ProgressSet() As String
    Dim s As String
    SKW_Quiet = True
    RolesDoc
    s = SKW_RunSet("Mini set", "", Array("SKW_TableRolesCheck|Tables one", "SKW_TableRolesCheck|Tables two"), False)
    CloseReport
    TW_ProgressSet = s & " ## " & SKW_ProgressLine & " ## " & SKW_ProgressProbe()
End Function

' ---------------------------------------------------------------------
' 1.8.1: the reports folder
' ---------------------------------------------------------------------
' Sets the folder the way the menu and admin do (the kit's setting), runs a report, then clears it and runs another.
Public Function TW_ReportsFolder(ByVal folder As String) As String
    Dim s As String, nm As String, pth As String
    SKW_Quiet = True
    RolesDoc
    SK_SetReportsDir folder
    s = "tools read=" & SKW_ReportsFolder()
    SKW_TableRolesCheck
    nm = SKW_LastReport.Name: pth = SKW_LastReport.Path
    s = s & " ## saved=" & nm & " in=" & pth & " exists=" & (Len(Dir$(pth & "\" & nm)) > 0) & " clean=" & SKW_LastReport.Saved
    CloseReport
    SKW_RunSet "Mini set", "", Array("SKW_TableRolesCheck|Tables one"), False
    s = s & " ## set=" & SKW_LastReport.Name & " in=" & SKW_LastReport.Path
    CloseReport
    SK_SetReportsDir ""
    SKW_TableRolesCheck
    s = s & " ## cleared: folder=[" & SKW_ReportsFolder() & "] path=[" & SKW_LastReport.Path & "]"
    CloseReport
    TW_ReportsFolder = s
End Function

' ---------------------------------------------------------------------
' 1.8.1: Delete Unused Styles
' ---------------------------------------------------------------------
Private Function HasStyle(ByVal d As Object, ByVal nm As String) As String
    Dim st As Object
    On Error Resume Next
    Set st = d.Styles(nm)
    If st Is Nothing Then HasStyle = nm & "=gone" Else HasStyle = nm & "=" & IIf(st.Visibility, "hidden", "shown")
End Function

' On the roles document: two unused custom styles (one based on the other), one custom style in use,
' an unused built-in style that shows in the pane, and a built-in style in use.
Public Function TW_DeleteUnused() As String
    Dim d As Object, s As String, a As Object
    SKW_Quiet = True
    Set d = RolesDoc()
    Set a = d.Styles.Add("ZZ Unused A", wdStyleTypeParagraph)
    d.Styles.Add "ZZ Unused B", wdStyleTypeParagraph
    d.Styles("ZZ Unused B").BaseStyle = "ZZ Unused A"
    d.Styles.Add "ZZ In Use", wdStyleTypeParagraph
    d.Paragraphs(1).Style = d.Styles("ZZ In Use")
    d.Styles("Intense Quote").Visibility = False
    d.Styles("Title").Visibility = False
    d.Paragraphs(d.Paragraphs.Count).Range.InsertBefore "A title line"
    d.Paragraphs(d.Paragraphs.Count).Style = d.Styles("Title")
    s = SKW_DeleteUnusedStyles("") & " ## fixable>0=" & (SKW_Fixable > 0) & " ## " & ReportText()
    CloseReport
    s = s & " ## before: " & HasStyle(d, "ZZ Unused A") & " " & HasStyle(d, "ZZ Unused B")
    d.Activate
    s = s & " ## " & Replace(SKW_DeleteUnusedStyles("fix"), vbCr, " / ")
    s = s & " ## after: " & HasStyle(d, "ZZ Unused A") & " " & HasStyle(d, "ZZ Unused B") & " " & HasStyle(d, "ZZ In Use") & " " & _
        HasStyle(d, "Intense Quote") & " " & HasStyle(d, "Title") & " " & HasStyle(d, "Normal") & " " & HasStyle(d, "Heading 1")
    TW_DeleteUnused = s
End Function

' ---------------------------------------------------------------------
' 1.9.0: the Stationkeeper app's standards workbook (Company Standards.xlsx, format 2)
' ---------------------------------------------------------------------
Private Function EdgeState(ByVal c As Object, ByVal which As Long) As String
    On Error Resume Next
    EdgeState = "?"
    With c.Borders(which)
        EdgeState = .LineStyle & "/" & .LineWidth & "/" & Hex$(.Color)
    End With
End Function

Private Function ParaStyleOf(ByVal c As Object) As String
    On Error Resume Next
    ParaStyleOf = c.Range.Paragraphs(1).Style.NameLocal
End Function

' Points the tools at the app's own workbook and styles a copy of the roles document from its Table looks and Table types.
Public Function TW_AppStandards(ByVal path As String) As String
    Dim prev As String, d As Object, c As Object, t As Object, s As String, st As Object, t3 As Object
    SKW_Quiet = True
    prev = SKW_StandardsPath()
    SKW_SetStandardsPath path
    Set d = RolesDoc()
    s = "app=" & SKW_AppStandards() & " types=" & SKW_TableTypes().Count & " first=" & SKW_TableTypes()(1)("type") & _
        " font=" & SKW_Setting("table_font", "?") & " changed=" & (Len(SKW_StdChanged()) > 0)
    s = s & " ## " & SKW_TableRolesCheck() & " ## " & ReportText()
    CloseReport
    d.Activate
    d.Save
    s = s & " ## " & Replace(SKW_TableRolesFixCopy(""), vbCr, " / ")
    Set c = ActiveDocument
    Set t = c.Tables(1)
    Set t3 = c.Tables(3)
    s = s & " ## same=" & (c.FullName = d.FullName)
    s = s & " cap=" & ParaStyleOf(t.Cell(1, 1)) & "|" & Replace(Replace(t.Cell(1, 1).Range.Text, Chr(13) & Chr(7), ""), vbCr, "") & "|fields=" & t.Cell(1, 1).Range.Fields.Count
    s = s & " head=" & ParaStyleOf(t.Cell(2, 1)) & "|" & Hex$(t.Cell(2, 1).Shading.BackgroundPatternColor) & "|" & Hex$(t.Cell(2, 1).Range.Font.Color)
    s = s & " div=" & ParaStyleOf(t.Cell(3, 1)) & "|" & Hex$(t.Cell(3, 1).Shading.BackgroundPatternColor)
    s = s & " body=" & ParaStyleOf(t.Cell(5, 1)) & "|" & t.Cell(5, 1).Range.Font.Name & "|" & t.Cell(5, 1).Range.Font.Size & "|" & t.Cell(5, 1).VerticalAlignment
    s = s & " total=" & ParaStyleOf(t.Cell(8, 1)) & "|" & Hex$(t.Cell(8, 1).Shading.BackgroundPatternColor) & "|top=" & EdgeState(t.Cell(8, 1), wdBorderTop)
    s = s & " note=" & ParaStyleOf(t.Cell(9, 1))
    s = s & " sub=" & ParaStyleOf(t3.Cell(3, 1)) & " pad=" & Format$(t.TopPadding, "0") & "/" & Format$(t.LeftPadding, "0") & " tblalign=" & t.Rows.Alignment
    s = s & " bodyedge=" & EdgeState(t.Cell(5, 2), wdBorderLeft) & " rep2=" & t.Rows(2).HeadingFormat
    Set st = Nothing
    On Error Resume Next
    Set st = c.Styles("PE Table Header")
    On Error GoTo 0
    If Not st Is Nothing Then s = s & " style=" & st.Font.Name & "|" & st.Font.Size & "|" & st.Font.Bold & "|" & st.ParagraphFormat.SpaceBefore
    s = s & " ## source head=" & ParaStyleOf(d.Tables(1).Cell(2, 1))
    If c.FullName <> d.FullName Then c.Close SaveChanges:=0
    SKW_SetStandardsPath prev
    d.Activate
    TW_AppStandards = s
End Function

' Assigning: the plain table of the roles document, read from the app's standards.
' Suggest and mark; set a row by hand; fix again (the hand-set row stays); change a word a guess would
' use (the role stays); add a row with no role (the check names it); suggest again (the guesses return).
Public Function TW_Assign(ByVal path As String) As String
    Dim prev As String, d As Object, t As Object, s As String, w0 As Single
    SKW_Quiet = True
    prev = SKW_StandardsPath()
    SKW_SetStandardsPath path
    Set d = RolesDoc()
    Set t = d.Tables(3)
    t.Cell(2, 1).Range.Select
    Selection.Collapse
    s = "here: " & Replace(SKW_ApplyTableRolesHere(), vbCr, " / ")
    s = s & " ## r=" & ParaStyleOf(t.Cell(1, 1)) & "," & ParaStyleOf(t.Cell(2, 1)) & "," & ParaStyleOf(t.Cell(3, 1))
    t.Cell(2, 1).Range.Select
    Selection.Collapse
    s = s & " ## set: " & Replace(SKW_AssignTableRole("total"), vbCr, " / ")
    t.Cell(3, 1).Range.Text = "Zeta"
    t.Cell(1, 1).Range.Select
    Selection.Collapse
    s = s & " ## again: " & Replace(SKW_ApplyTableRolesHere(), vbCr, " / ")
    s = s & " ## kept=" & ParaStyleOf(t.Cell(2, 1)) & "," & ParaStyleOf(t.Cell(3, 1))
    t.Rows.Add
    t.Cell(4, 1).Range.Text = "New row"
    t.Cell(4, 1).Range.Style = d.Styles("Normal")
    s = s & " ## check: " & SKW_TableRolesCheck() & " ## " & ReportText()
    CloseReport
    d.Activate
    t.Cell(2, 1).Range.Select
    Selection.Collapse
    s = s & " ## suggest: " & Replace(SKW_AssignTableRole("suggest"), vbCr, " / ")
    s = s & " ## fresh=" & ParaStyleOf(t.Cell(2, 1)) & "," & ParaStyleOf(t.Cell(3, 1)) & "," & ParaStyleOf(t.Cell(4, 1))
    On Error Resume Next
    w0 = ActiveWindow.StyleAreaWidth
    ActiveWindow.View.Type = wdPrintView
    ActiveWindow.StyleAreaWidth = 0
    s = s & " ## show: " & Left$(SKW_ShowTableRoles(), 22) & " width>0=" & (ActiveWindow.StyleAreaWidth > 0)
    s = s & " hide: " & SKW_ShowTableRoles() & " width=" & ActiveWindow.StyleAreaWidth
    ActiveWindow.StyleAreaWidth = w0
    On Error GoTo 0
    SKW_SetStandardsPath prev
    TW_Assign = s
End Function

' ---------------------------------------------------------------------
' 1.10.0: the quick tools. A saved document with two tables, three captions with fields, one typed
' caption number and one cross-reference. All text is fictional.
' ---------------------------------------------------------------------
Private Sub QuickStyles(ByVal d As Object)
    Dim nm As Variant
    For Each nm In Array("AA Table Head L1", "AA Table Body", "AA Table Bullet L1", "AA Caption-Table", "AA Caption-Figure")
        d.Styles.Add CStr(nm), wdStyleTypeParagraph
    Next
    ' The caption styles carry the layout: one tab stop, and for figures a hanging indent to it.
    d.Styles("AA Caption-Table").ParagraphFormat.TabStops.Add 72
    With d.Styles("AA Caption-Figure").ParagraphFormat
        .TabStops.Add 72
        .LeftIndent = 72
        .FirstLineIndent = -72
    End With
    d.Styles.Add "AA Caption-Action", wdStyleTypeCharacter
    d.Styles("AA Caption-Action").Font.Italic = True
End Sub

Private Sub AddField(ByVal d As Object, ByVal code As String)
    d.Fields.Add AtEnd(d), wdFieldEmpty, code, False
End Sub

Public Function TW_QuickBuild(ByVal savePath As String) As String
    Dim d As Object, t As Object, rg As Object, b As Object
    SKW_Quiet = True
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Delete
    d.ActiveWindow.View.ShowFieldCodes = False
    QuickStyles d
    AddPara d, "Approach", d.Styles(wdStyleHeading1).NameLocal
    AddPara d, "Text before the first table."
    ' Table A: row 1 is the caption with a heading number and a count, row 2 the header, row 3 the body.
    Set t = d.Tables.Add(AtEnd(d), 3, 2)
    t.Cell(2, 1).Range.Text = "Item": t.Cell(2, 2).Range.Text = "FY26"
    t.Cell(3, 1).Range.Text = "Engineer": t.Cell(3, 2).Range.Text = "12"
    Set rg = t.Cell(3, 1).Range
    rg.MoveEnd wdCharacter, -1
    rg.InsertAfter vbCr & "A bullet in the cell"
    t.Cell(3, 1).Range.Paragraphs(2).Style = d.Styles("AA Table Bullet L1")
    t.Rows(1).Cells.Merge
    t.Cell(1, 1).Range.Text = "Table "
    Set rg = t.Cell(1, 1).Range
    rg.MoveEnd wdCharacter, -1
    rg.Collapse 0
    d.Fields.Add rg, wdFieldEmpty, "STYLEREF 1 \s", False
    Set rg = t.Cell(1, 1).Range
    rg.MoveEnd wdCharacter, -1
    rg.InsertAfter "-"
    Set rg = t.Cell(1, 1).Range
    rg.MoveEnd wdCharacter, -1
    rg.Collapse 0
    d.Fields.Add rg, wdFieldEmpty, "SEQ Table \* ARABIC \s 1", False
    Set rg = t.Cell(1, 1).Range
    rg.MoveEnd wdCharacter, -1
    rg.InsertAfter vbTab & "Costs by year. Shows the U.S. total."
    ' A tab stop set by hand on this caption.
    t.Cell(1, 1).Range.ParagraphFormat.TabStops.Add 144
    d.Content.InsertParagraphAfter
    ' Figure caption with no heading number and no action caption.
    AtEnd(d).InsertAfter "Figure "
    AddField d, "SEQ Figure \* ARABIC"
    AtEnd(d).InsertAfter ": Ground segment" & vbCr
    ' Figure caption counted as a table, with a period as separator, an abbreviation and an action caption.
    AtEnd(d).InsertAfter "Figure "
    AddField d, "STYLEREF 1 \s"
    AtEnd(d).InsertAfter "."
    AddField d, "SEQ Table \* ARABIC \s 1"
    AtEnd(d).InsertAfter "  Design vs. build. Build wins." & vbCr
    ' The bookmark a cross-reference to "only label and number" makes: it ends right after the number.
    Set rg = FindText(d, "Design vs. build").Paragraphs(1).Range
    Set b = d.Range(rg.Start, rg.Fields(rg.Fields.Count).Result.End + 1)
    d.Bookmarks.Add "_RefQuick1", b
    AddPara d, "Management", d.Styles(wdStyleHeading1).NameLocal
    ' A caption whose number is typed, in the table caption style.
    AddPara d, "Table 2-1" & vbTab & "Staffing", "AA Caption-Table"
    Set t = d.Tables.Add(AtEnd(d), 2, 2)
    t.Cell(1, 1).Range.Text = "Name": t.Cell(1, 2).Range.Text = "Count"
    t.Cell(2, 1).Range.Text = "Alpha": t.Cell(2, 2).Range.Text = "3"
    d.Content.InsertParagraphAfter
    AtEnd(d).InsertAfter "See "
    AddField d, "REF _RefQuick1 \h"
    AtEnd(d).InsertAfter " for the comparison." & vbCr
    d.Fields.Update
    d.SaveAs2 FileName:=savePath, FileFormat:=wdFormatXMLDocument
    d.Range(0, 0).Select
    TW_QuickBuild = "saved=" & d.Name & " tables=" & d.Tables.Count & " fields=" & d.Fields.Count & " capA=" & _
        Replace(Replace(d.Tables(1).Cell(1, 1).Range.Text, Chr(13) & Chr(7), ""), vbTab, ">") & " ref=" & FindText(d, "See ").Paragraphs(1).Range.Fields(1).Result.Text
End Function

Private Function QuickDoc() As Object
    Dim d As Object
    For Each d In Documents
        If d.Name = "Quick 1.10.docx" Then Set QuickDoc = d
    Next
    QuickDoc.Activate
End Function

Private Function CharStyleOf(ByVal r As Object) As String
    On Error Resume Next
    CharStyleOf = r.CharacterStyle
End Function

' The character style on the last character of a found text.
Private Function StyleAtEndOf(ByVal d As Object, ByVal txt As String) As String
    Dim r As Object
    Set r = FindText(d, txt)
    StyleAtEndOf = CharStyleOf(d.Range(r.End - 1, r.End))
End Function

Private Function TableState(ByVal t As Object, ByVal hdr As Long) As String
    Dim s As String, p As Object
    s = "cap=" & ParaStyleOf(t.Cell(1, 1)) & " head=" & ParaStyleOf(t.Cell(hdr, 1)) & " body="
    For Each p In t.Cell(hdr + 1, 1).Range.Paragraphs
        s = s & p.Style.NameLocal & ","
    Next
    TableState = s & " pad=" & Format$(t.TopPadding, "0.00") & "/" & Format$(t.BottomPadding, "0.00") & "/" & Format$(t.LeftPadding, "0.00") & "/" & Format$(t.RightPadding, "0.00")
End Function

' Quick Table Format: the check, then a copy with every table set.
Public Function TW_QuickTable(ByVal arg As String) As String
    Dim d As Object, c As Object, s As String, prev As String, target As String
    SKW_Quiet = True
    target = Split(arg, "|")(0)
    prev = SKW_StandardsPath()
    SKW_SetStandardsPath Split(arg, "|")(1)
    Set d = QuickDoc()
    s = SKW_QuickTableCheck() & " ## fixable=" & SKW_Fixable & " ## " & ReportText()
    CloseReport
    d.Activate
    s = s & " ## " & Replace(SKW_QuickTableFixCopy(target), vbCr, " / ")
    Set c = ActiveDocument
    s = s & " ## same=" & (c.FullName = d.FullName) & " A: " & TableState(c.Tables(1), 2) & " B: " & TableState(c.Tables(2), 1)
    s = s & " ## source A: " & TableState(d.Tables(1), 2)
    If c.FullName <> d.FullName Then c.Close SaveChanges:=0
    d.Activate
    SKW_SetStandardsPath prev
    TW_QuickTable = s
End Function

' Quick Caption Format: the check, then a copy with every caption set.
Public Function TW_QuickCaption(ByVal arg As String) As String
    Dim d As Object, c As Object, s As String, prev As String, target As String
    SKW_Quiet = True
    target = Split(arg, "|")(0)
    prev = SKW_StandardsPath()
    SKW_SetStandardsPath Split(arg, "|")(1)
    Set d = QuickDoc()
    s = SKW_QuickCaptionCheck() & " ## fixable=" & SKW_Fixable & " ## " & ReportText()
    CloseReport
    d.Activate
    s = s & " ## " & Replace(SKW_QuickCaptionFixCopy(target), vbCr, " / ")
    Set c = ActiveDocument
    s = s & " ## same=" & (c.FullName = d.FullName) & " capA=" & ParaStyleOf(c.Tables(1).Cell(1, 1)) & _
        " title=" & StyleAtEndOf(c, "Costs by yea") & " period=" & StyleAtEndOf(c, "Costs by year.") & " end=" & StyleAtEndOf(c, "U.S. total.") & _
        " fig1=" & FindText(c, "Ground segment").Paragraphs(1).Style.NameLocal & "|" & StyleAtEndOf(c, "Ground segment") & _
        " fig2=" & FindText(c, "Design vs.").Paragraphs(1).Style.NameLocal & "|vs=" & StyleAtEndOf(c, "Design vs.") & "|period=" & StyleAtEndOf(c, "Design vs. build.") & _
        "|end=" & StyleAtEndOf(c, "Build wins.") & " fields=" & c.Fields.Count
    s = s & " sepF1=" & CapState(c, "Ground segment") & " bm=" & c.Bookmarks("_RefQuick1").Range.Text & _
        " tabsA=" & CustomTabs(c.Tables(1).Cell(1, 1).Range.ParagraphFormat.TabStops) & " tabsF2=" & _
        CustomTabs(FindText(c, "Design vs.").Paragraphs(1).Range.ParagraphFormat.TabStops)
    s = s & " ## source capA=" & ParaStyleOf(d.Tables(1).Cell(1, 1)) & " period=" & StyleAtEndOf(d, "Costs by year.")
    If c.FullName <> d.FullName Then c.Close SaveChanges:=0
    d.Activate
    SKW_SetStandardsPath prev
    TW_QuickCaption = s
End Function

Private Function CodesOf(ByVal p As Object) As String
    Dim f As Object, s As String
    For Each f In p.Fields
        s = s & "{" & Trim$(f.Code.Text) & "}"
    Next
    CodesOf = s
End Function

Private Function CapState(ByVal d As Object, ByVal txt As String) As String
    Dim p As Object
    Set p = FindText(d, txt).Paragraphs(1).Range
    CapState = Replace(Replace(Replace(p.Text, vbCr, ""), Chr(7), ""), vbTab, ">") & " " & CodesOf(p)
End Function

' Caption Numbering Check and its fix in a copy, under the standards workbook named.
Public Function TW_QuickNumber(ByVal arg As String) As String
    Dim d As Object, c As Object, s As String, a As Variant, prev As String
    a = Split(arg, "|")
    SKW_Quiet = True
    prev = SKW_StandardsPath()
    SKW_SetStandardsPath a(0)
    Set d = QuickDoc()
    s = SKW_CaptionNumberCheck() & " ## fixable=" & SKW_Fixable & " saved=" & d.Saved & " ## " & ReportText()
    CloseReport
    d.Activate
    s = s & " ## " & Replace(SKW_CaptionNumberFixCopy(a(1)), vbCr, " / ")
    Set c = ActiveDocument
    c.ActiveWindow.View.ShowFieldCodes = False
    s = s & " ## same=" & (c.FullName = d.FullName) & " A=" & CapState(c, "Costs by year") & " F1=" & CapState(c, "Ground segment") & _
        " F2=" & CapState(c, "Design vs.") & " T=" & CapState(c, "Staffing") & " ref=" & FindText(c, "See ").Paragraphs(1).Range.Fields(1).Result.Text
    s = s & " ## source F1=" & CapState(d, "Ground segment")
    If c.FullName <> d.FullName Then c.Close SaveChanges:=0
    d.Activate
    SKW_SetStandardsPath prev
    TW_QuickNumber = s
End Function

' The three tools at the cursor, on the document itself.
Public Function TW_QuickHere(ByVal std As String) As String
    Dim d As Object, s As String, prev As String
    SKW_Quiet = True
    prev = SKW_StandardsPath()
    SKW_SetStandardsPath std
    Set d = QuickDoc()
    d.Tables(2).Cell(2, 1).Range.Select
    Selection.Collapse
    s = "table: " & Replace(SKW_QuickTableHere(), vbCr, " / ") & " ## B: " & TableState(d.Tables(2), 1)
    FindText(d, "Design vs.").Select
    Selection.Collapse
    s = s & " ## caption: " & Replace(SKW_QuickCaptionHere(), vbCr, " / ") & " ## period=" & StyleAtEndOf(d, "Design vs. build.")
    FindText(d, "Ground segment").Select
    Selection.Collapse
    s = s & " ## number: " & Replace(SKW_CaptionNumberHere(), vbCr, " / ") & " ## F1=" & CapState(d, "Ground segment")
    FindText(d, "Staffing").Select
    Selection.Collapse
    s = s & " ## typed: " & Replace(SKW_CaptionNumberHere(), vbCr, " / ") & " ## T=" & CapState(d, "Staffing")
    FindText(d, "Text before").Select
    Selection.Collapse
    s = s & " ## none: " & Replace(SKW_QuickCaptionHere(), vbCr, " / ")
    SKW_SetStandardsPath prev
    ' With a workbook that is not the app's Global Standards, every quick tool says so and changes nothing.
    d.Tables(1).Cell(2, 1).Range.Select
    Selection.Collapse
    s = s & " ## nostd: " & SKW_QuickTableHere() & " | " & SKW_QuickTableCheck() & " | " & SKW_QuickCaptionHere() & " | " & SKW_QuickCaptionCheck() & _
        " | " & SKW_CaptionNumberCheck() & " | " & SKW_CaptionNumberHere()
    TW_QuickHere = s
End Function

Public Function TW_QuickClose() As String
    QuickDoc().Close SaveChanges:=0
    TW_QuickClose = "closed"
End Function

' 1.11.0: a workbook Word's picker names by its OneDrive or SharePoint web address is found in the synced
' folder on this PC; one that is not synced is refused with the reason, and the workbook in use stays.
Public Function TW_LocalPath(ByVal folder As String) As String
    Dim prev As String, s As String
    SKW_Quiet = True
    prev = SKW_StandardsPath()
    SKW_TestRoots = folder
    s = "plain=" & SKW_LocalPath("C:\Some Folder\Book.xlsx")
    s = s & " ## found=" & Mid$(SKW_LocalPath("https://kestrel.sharepoint.com/sites/Proposals/Shared%20Documents/Team%20library/Team%20standards.xlsx?web=1"), Len(folder) + 1)
    s = s & " ## choose=" & Left$(Replace(SKW_ChooseStandards("https://kestrel.sharepoint.com/sites/Proposals/Shared%20Documents/Team%20standards.xlsx"), vbCr, " / "), 60)
    s = s & " ## missing=" & Left$(Replace(SKW_ChooseStandards("https://kestrel.sharepoint.com/sites/Proposals/Shared%20Documents/No%20Such%20Book.xlsx"), vbCr, " / "), 150)
    s = s & " ## kept=" & (SKW_StandardsPath() = folder & "\Team standards.xlsx")
    SKW_TestRoots = ""
    SKW_SetStandardsPath prev
    TW_LocalPath = s
End Function

' ---------------------------------------------------------------------
' 1.12.0: headers and footers by page size. Five fictional sections: portrait, landscape (own header),
' portrait and landscape (both following the section before), landscape (the new header and footer).
' ---------------------------------------------------------------------
Public Function TW_HeadersBuild(ByVal savePath As String) As String
    Dim d As Object, i As Long, r As Object, s As Object
    SKW_Quiet = True
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Delete
    d.ActiveWindow.View.ShowFieldCodes = False
    d.Content.InsertAfter "Body one" & vbCr & "Body two" & vbCr & "Body three" & vbCr & "Body four" & vbCr & "Body five"
    For i = 5 To 2 Step -1
        Set r = d.Paragraphs(i).Range
        r.Collapse wdCollapseStart
        r.InsertBreak wdSectionBreakNextPage
    Next
    d.Sections(2).PageSetup.Orientation = wdOrientLandscape
    d.Sections(4).PageSetup.Orientation = wdOrientLandscape
    d.Sections(5).PageSetup.Orientation = wdOrientLandscape
    d.Sections(1).Headers(wdHeaderFooterPrimary).Range.Text = "Old portrait header"
    d.Sections(1).Footers(wdHeaderFooterPrimary).Range.Text = "Old footer"
    d.Sections(2).Headers(wdHeaderFooterPrimary).LinkToPrevious = False
    d.Sections(2).Headers(wdHeaderFooterPrimary).Range.Text = "Old landscape header"
    d.Sections(5).Headers(wdHeaderFooterPrimary).LinkToPrevious = False
    d.Sections(5).Headers(wdHeaderFooterPrimary).Range.Text = "New landscape header"
    d.Sections(5).Footers(wdHeaderFooterPrimary).LinkToPrevious = False
    d.Sections(5).Footers(wdHeaderFooterPrimary).Range.Text = "New footer, page "
    Set r = d.Sections(5).Footers(wdHeaderFooterPrimary).Range
    r.MoveEnd wdCharacter, -1
    r.Collapse 0
    r.Fields.Add r, wdFieldPage
    d.Sections(3).Headers(wdHeaderFooterPrimary).PageNumbers.RestartNumberingAtSection = True
    d.Sections(3).Headers(wdHeaderFooterPrimary).PageNumbers.StartingNumber = 7
    d.SaveAs2 FileName:=savePath, FileFormat:=wdFormatXMLDocument
    d.Range(0, 0).Select
    TW_HeadersBuild = "saved=" & d.Name & " sections=" & d.Sections.Count & " kinds=" & SKW_PageKinds() & " " & HeadState(d)
End Function

Private Function HeadState(ByVal d As Object) As String
    Dim s As Object, t As String, i As Long
    For Each s In d.Sections
        i = i + 1
        t = t & " [" & i & " " & IIf(i > 1 And s.Headers(wdHeaderFooterPrimary).LinkToPrevious, "linked", "own") & ":" & _
            Replace(s.Headers(wdHeaderFooterPrimary).Range.Text, vbCr, "") & " / " & IIf(i > 1 And s.Footers(wdHeaderFooterPrimary).LinkToPrevious, "linked", "own") & ":" & _
            Replace(s.Footers(wdHeaderFooterPrimary).Range.Text, vbCr, "") & "]"
    Next
    HeadState = Mid$(t, 2) & " restart3=" & d.Sections(3).Headers(wdHeaderFooterPrimary).PageNumbers.RestartNumberingAtSection & "/" & _
        d.Sections(3).Headers(wdHeaderFooterPrimary).PageNumbers.StartingNumber & " pages=" & d.ComputeStatistics(wdStatisticPages)
End Function

Private Function HeadDoc() As Object
    Dim d As Object
    For Each d In Documents
        If d.Name = "Headers 1.12.docx" Then Set HeadDoc = d
    Next
    HeadDoc.Activate
End Function

' The map, then every landscape section given section 5's header and footer, in a copy.
Public Function TW_Headers(ByVal target As String) As String
    Dim d As Object, c As Object, s As String
    SKW_Quiet = True
    Set d = HeadDoc()
    ' Reading the headers to describe the document (HeadState) marks it changed; the tools need a saved file.
    If Not d.Saved Then d.Save
    s = SKW_HeaderMap() & " saved=" & d.Saved & " ## " & ReportText()
    CloseReport
    d.Activate
    d.Sections(5).Range.Paragraphs(1).Range.Select
    Selection.Collapse
    s = s & " ## check: " & SKW_HeaderReplaceCheck("Letter landscape", "section", "both") & " fixable=" & SKW_Fixable & " ## " & ReportText()
    CloseReport
    d.Activate
    s = s & " ## " & Replace(SKW_HeaderReplaceCopy(target, "Letter landscape", "section", "both"), vbCr, " / ")
    Set c = ActiveDocument
    s = s & " ## same=" & (c.FullName = d.FullName) & " copy: " & HeadState(c) & " ## source: " & HeadState(d)
    If c.FullName <> d.FullName Then c.Close SaveChanges:=0
    d.Activate
    TW_Headers = s
End Function

' Every portrait section given a Quick Part as its header, in a copy. The Quick Part is made in this template for the test and removed again.
Public Function TW_HeadersQuickPart(ByVal target As String) As String
    Dim d As Object, c As Object, s As String, tmpl As Object, r As Object, bb As Object
    SKW_Quiet = True
    Set d = HeadDoc()
    Set tmpl = d.AttachedTemplate
    Set r = d.Sections(5).Headers(wdHeaderFooterPrimary).Range
    r.MoveEnd wdCharacter, -1
    On Error Resume Next
    tmpl.BuildingBlockEntries("SK Test Header").Delete
    On Error GoTo 0
    Set bb = tmpl.BuildingBlockEntries.Add("SK Test Header", wdTypeQuickParts, "General", r)
    If Not d.Saved Then d.Save
    d.Sections(1).Range.Paragraphs(1).Range.Select
    Selection.Collapse
    s = "missing: " & SKW_HeaderReplaceCheck("Letter portrait", "qp:No Such Part|", "both")
    s = s & " ## check: " & SKW_HeaderReplaceCheck("Letter portrait", "qp:SK Test Header|", "both")
    CloseReport
    d.Activate
    s = s & " ## " & Replace(SKW_HeaderReplaceCopy(target, "Letter portrait", "qp:SK Test Header|", "both"), vbCr, " / ")
    Set c = ActiveDocument
    s = s & " ## same=" & (c.FullName = d.FullName) & " copy: " & HeadState(c)
    If c.FullName <> d.FullName Then c.Close SaveChanges:=0
    On Error Resume Next
    tmpl.BuildingBlockEntries("SK Test Header").Delete
    tmpl.Saved = True
    ThisDocument.Saved = True
    On Error GoTo 0
    d.Activate
    d.Close SaveChanges:=0
    TW_HeadersQuickPart = s
End Function

' ---------------------------------------------------------------------
' 1.13.0: chapter numbers in page numbers, and restart or continue. Four fictional sections: chapter one,
' chapter two (restarts at 1), a landscape page inside chapter two (restarts at 5), chapter three (already
' includes the chapter number). Heading 1 is numbered; Heading 2 is not.
' ---------------------------------------------------------------------
Private Function ChapState(ByVal d As Object) As String
    Dim s As Object, t As String, i As Long, pn As Object
    For Each s In d.Sections
        i = i + 1
        Set pn = s.Headers(wdHeaderFooterPrimary).PageNumbers
        t = t & " [" & i & " " & IIf(pn.IncludeChapterNumber, "on level" & (pn.HeadingLevelForChapter + 1) & " sep" & pn.ChapterPageSeparator, "off") & _
            IIf(pn.RestartNumberingAtSection, " restart" & pn.StartingNumber, "") & "]"
    Next
    ChapState = Mid$(t, 2) & " pages=" & d.ComputeStatistics(wdStatisticPages)
End Function

' arg: the workbook | the document to make | the copy with chapter numbers | the copy without
Public Function TW_Chapters(ByVal arg As String) As String
    Dim a() As String, d As Object, c As Object, s As String, prev As String, lt As Object, i As Long, r As Object, pn As Object, v As Variant
    SKW_Quiet = True
    a = Split(arg, "|")
    prev = SKW_StandardsPath()
    SKW_SetStandardsPath a(0)
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Delete
    d.ActiveWindow.View.ShowFieldCodes = False
    d.Content.InsertAfter "Chapter One" & vbCr & "A part" & vbCr & "Body one" & vbCr & "Chapter Two" & vbCr & "Body two" & vbCr & "Wide page" & vbCr & "Chapter Three" & vbCr & "Body three"
    For Each v In Array(7, 6, 4)
        Set r = d.Paragraphs(CLng(v)).Range
        r.Collapse wdCollapseStart
        r.InsertBreak wdSectionBreakNextPage
    Next
    Set lt = d.ListTemplates.Add(OutlineNumbered:=True)
    lt.ListLevels(1).NumberFormat = "%1"
    lt.ListLevels(1).NumberStyle = wdListNumberStyleArabic
    For i = 1 To d.Paragraphs.Count
        Select Case Replace(d.Paragraphs(i).Range.Text, vbCr, "")
            Case "Chapter One", "Chapter Two", "Chapter Three"
                d.Paragraphs(i).Style = d.Styles(wdStyleHeading1)
                d.Paragraphs(i).Range.ListFormat.ApplyListTemplate ListTemplate:=lt, ContinuePreviousList:=(i > 1)
            Case "A part"
                d.Paragraphs(i).Style = d.Styles(wdStyleHeading2)
                d.Paragraphs(i).Range.ListFormat.RemoveNumbers
        End Select
    Next
    d.Sections(1).Footers(wdHeaderFooterPrimary).Range.Text = "Page "
    Set r = d.Sections(1).Footers(wdHeaderFooterPrimary).Range
    r.MoveEnd wdCharacter, -1
    r.Collapse 0
    r.Fields.Add r, wdFieldPage
    Set pn = d.Sections(2).Headers(wdHeaderFooterPrimary).PageNumbers
    pn.RestartNumberingAtSection = True
    pn.StartingNumber = 1
    d.Sections(3).PageSetup.Orientation = wdOrientLandscape
    Set pn = d.Sections(3).Headers(wdHeaderFooterPrimary).PageNumbers
    pn.RestartNumberingAtSection = True
    pn.StartingNumber = 5
    Set pn = d.Sections(4).Headers(wdHeaderFooterPrimary).PageNumbers
    pn.IncludeChapterNumber = True
    pn.HeadingLevelForChapter = 0
    pn.ChapterPageSeparator = wdSeparatorHyphen
    d.SaveAs2 FileName:=a(1), FileFormat:=wdFormatXMLDocument
    s = "saved=" & d.Name & " sections=" & d.Sections.Count & " h1=" & d.Paragraphs(1).Range.ListFormat.ListString & " " & ChapState(d)
    s = s & " ## default=" & SKW_ChapterDefault()
    If Not d.Saved Then d.Save
    s = s & " ## on: " & SKW_ChapterNumbersCheck("on", 1, "-") & " fixable=" & SKW_Fixable & " saved=" & d.Saved & " ## " & ReportText()
    CloseReport
    d.Activate
    s = s & " ## " & Replace(SKW_ChapterNumbersCopy(a(2), "on", 1, "-"), vbCr, " / ")
    Set c = ActiveDocument
    s = s & " ## same=" & (c.FullName = d.FullName) & " copy on: " & ChapState(c)
    If c.FullName <> d.FullName Then c.Close SaveChanges:=0
    d.Activate
    s = s & " ## off: " & SKW_ChapterNumbersCheck("off", 0, "") & " fixable=" & SKW_Fixable
    CloseReport
    d.Activate
    s = s & " ## " & Replace(SKW_ChapterNumbersCopy(a(3), "off", 0, ""), vbCr, " / ")
    Set c = ActiveDocument
    s = s & " ## same=" & (c.FullName = d.FullName) & " copy off: " & ChapState(c)
    If c.FullName <> d.FullName Then c.Close SaveChanges:=0
    d.Activate
    s = s & " ## level2: " & SKW_ChapterNumbersCheck("on", 2, "-") & " fixable=" & SKW_Fixable
    s = s & " ## level2copy: " & SKW_ChapterNumbersCopy(a(2) & ".x.docx", "on", 2, "-") & " left=" & (Len(Dir$(a(2) & ".x.docx")) > 0)
    ' Restart or continue. Section 2 of a new document sits inside chapter one: a landscape page.
    s = s & " ## rcheck: " & SKW_PageRestartCheck("chapter", 0) & " fixable=" & SKW_Fixable & " saved=" & d.Saved & " ## " & ReportText()
    CloseReport
    d.Activate
    s = s & " ## " & Replace(SKW_PageRestartCopy(a(2) & ".r.docx", "chapter", 0), vbCr, " / ")
    Set c = ActiveDocument
    s = s & " ## same=" & (c.FullName = d.FullName) & " copy chapter: " & ChapState(c)
    If c.FullName <> d.FullName Then c.Close SaveChanges:=0
    d.Activate
    s = s & " ## ccheck: " & SKW_PageRestartCheck("continue", 0) & " fixable=" & SKW_Fixable
    CloseReport
    d.Activate
    s = s & " ## " & Replace(SKW_PageRestartCopy(a(2) & ".c.docx", "continue", 0), vbCr, " / ")
    Set c = ActiveDocument
    s = s & " ## same=" & (c.FullName = d.FullName) & " copy continue: " & ChapState(c)
    If c.FullName <> d.FullName Then c.Close SaveChanges:=0
    d.Activate
    s = s & " ## nochapter: " & SKW_PageRestartCheck("chapter", 3) & " fixable=" & SKW_Fixable
    s = s & " ## source: " & ChapState(d)
    SKW_SetStandardsPath prev
    d.Close SaveChanges:=0
    TW_Chapters = s
End Function

' ---------------------------------------------------------------------
' 1.14.0: Remap Style by what each paragraph is. A fictional document: plain paragraphs in Normal (one with
' a bold word, one bold throughout and indented by hand), bullets applied by hand at levels 1, 2 and 4 and a
' number applied by hand (Word puts those in List Paragraph), one bullet put back in Normal, a typed bullet,
' and a table cell.
' ---------------------------------------------------------------------
Private Function RemapPara(ByVal d As Object, ByVal starts As String) As Object
    Dim p As Object
    For Each p In d.Paragraphs
        If Left$(p.Range.Text, Len(starts)) = starts Then Set RemapPara = p: Exit Function
    Next
End Function

Private Function RemapState(ByVal d As Object) As String
    Dim v As Variant, p As Object, t As String
    For Each v In Array("Plain one", "Whole bold", "Bullet A", "Bullet B", "Bullet D", "Bullet N", "Numbered", ChrW$(8226), "Cell", "Plain two")
        Set p = RemapPara(d, CStr(v))
        t = t & " [" & IIf(v = ChrW$(8226), "Typed", v) & ": " & p.Range.ParagraphStyle.NameLocal
        If p.Range.ListFormat.ListType <> wdListNoNumbering Then t = t & " list" & p.Range.ListFormat.ListLevelNumber & IIf(Len(p.Range.ListFormat.ListString) > 0, "+mark", "")
        Select Case CStr(v)
            Case "Plain one": t = t & " boldword=" & (p.Range.Words(3).Font.Bold = True) & " first=" & (p.Range.Words(1).Font.Bold = True)
            Case "Whole bold": t = t & " bold=" & (p.Range.Font.Bold = True) & " indent=" & CLng(p.LeftIndent) & " size=" & p.Range.Font.Size
            Case "Bullet B": t = t & " italicword=" & (p.Range.Words(3).Font.Italic = True)
        End Select
        t = t & "]"
    Next
    RemapState = Mid$(t, 2)
End Function

Private Function RemapBuild() As Object
    Dim d As Object, ltB As Object, ltN As Object, p As Object, i As Long, r As Object, tb As Object
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Delete
    d.ActiveWindow.View.ShowFieldCodes = False
    d.Content.InsertAfter "Plain one here" & vbCr & "Whole bold line" & vbCr & "Bullet A item" & vbCr & "Bullet B item" & vbCr & "Bullet D item" & vbCr & "Bullet N item" & vbCr & _
        "Numbered item" & vbCr & ChrW$(8226) & vbTab & "Typed bullet" & vbCr & "Plain two here" & vbCr & "After"
    For Each p In d.Paragraphs
        p.Style = d.Styles(wdStyleNormal)
    Next
    RemapPara(d, "Plain one").Range.Words(3).Font.Bold = True
    Set p = RemapPara(d, "Whole bold")
    p.Range.Font.Bold = True
    p.Range.Font.Size = 9
    p.LeftIndent = 36
    Set ltB = d.ListTemplates.Add(OutlineNumbered:=True)
    For i = 1 To 4
        ltB.ListLevels(i).NumberFormat = ChrW$(8226)
        ltB.ListLevels(i).NumberStyle = wdListNumberStyleBullet
    Next
    RemapPara(d, "Bullet A").Range.ListFormat.ApplyListTemplateWithLevel ListTemplate:=ltB, ContinuePreviousList:=False, ApplyLevel:=1
    RemapPara(d, "Bullet B").Range.ListFormat.ApplyListTemplateWithLevel ListTemplate:=ltB, ContinuePreviousList:=True, ApplyLevel:=2
    RemapPara(d, "Bullet D").Range.ListFormat.ApplyListTemplateWithLevel ListTemplate:=ltB, ContinuePreviousList:=True, ApplyLevel:=4
    RemapPara(d, "Bullet N").Range.ListFormat.ApplyListTemplateWithLevel ListTemplate:=ltB, ContinuePreviousList:=True, ApplyLevel:=1
    ' Word moved the four above to List Paragraph when they were bulleted. This one is put back in Normal, bullet and all.
    RemapPara(d, "Bullet N").Style = d.Styles(wdStyleNormal)
    RemapPara(d, "Bullet B").Range.Words(3).Font.Italic = True
    Set ltN = d.ListTemplates.Add(OutlineNumbered:=True)
    ltN.ListLevels(1).NumberStyle = wdListNumberStyleArabic
    ltN.ListLevels(1).NumberFormat = "%1."
    RemapPara(d, "Numbered").Range.ListFormat.ApplyListTemplateWithLevel ListTemplate:=ltN, ContinuePreviousList:=False, ApplyLevel:=1
    Set r = RemapPara(d, "After").Range
    Set tb = d.Tables.Add(r, 1, 1)
    tb.Cell(1, 1).Range.Text = "Cell text"
    tb.Cell(1, 1).Range.Style = d.Styles(wdStyleNormal)
    d.UndoClear
    Set RemapBuild = d
End Function

Public Function TW_RemapKinds(ByVal std As String) As String
    Dim d As Object, s As String, prev As String, stage As String, c As Object
    SKW_Quiet = True
    On Error GoTo Bad
    stage = "setup"
    prev = SKW_StandardsPath()
    SKW_SetStandardsPath std
    Set d = RemapBuild()
    stage = "state"
    s = "start: " & RemapState(d)
    stage = "check"
    s = s & " ## hint: " & SKW_RemapCheck("Normal>Body Text")
    CloseReport
    d.Activate
    s = s & " ## check: " & SKW_RemapCheck("Normal>Body Text|List Paragraph>Body Text") & " fixable=" & SKW_Fixable & " ## " & ReportText()
    s = s & " ## key2=" & SKW_RemapRowKey(1)
    CloseReport
    d.Activate
    stage = "all"
    s = s & " ## all: " & Replace(SKW_RemapApply("Normal>Body Text|List Paragraph>Body Text", "all", "all", ""), vbCr, " / ") & " ## " & RemapState(d)
    d.Undo 1
    s = s & " ## undone: " & RemapState(d)
    stage = "textrow"
    s = s & " ## textrow: " & Replace(SKW_RemapApply("Normal>Body Text", "text", "all", "Normal|plain|0"), vbCr, " / ") & " ## " & RemapState(d)
    d.Undo 1
    stage = "nonesel"
    RemapPara(d, "Plain one").Range.Select
    s = s & " ## nonesel: " & Replace(SKW_RemapApply("Normal>Body Text", "none", "selection", ""), vbCr, " / ") & " ## " & RemapState(d)
    d.Undo 1
    s = s & " ## listsonly: " & Replace(SKW_RemapApply("Normal>|List Paragraph>", "all", "all", ""), vbCr, " / ") & " ## " & RemapState(d)
    d.Undo 1
    s = s & " ## tablerow: " & Replace(SKW_RemapApply("Normal>Body Text", "all", "all", "Normal|table|0"), vbCr, " / ") & " ## " & RemapState(d)
    SKW_SetStandardsPath prev
    d.Close SaveChanges:=0
    TW_RemapKinds = s
    Exit Function
Bad:
    TW_RemapKinds = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    SKW_SetStandardsPath prev
    d.Close SaveChanges:=0
End Function

' 1.15.0: the Remap Style window on the same document. Picks come from lists of the document's styles.
Public Function TW_RemapForm(ByVal std As String) As String
    Dim d As Object, s As String, prev As String, stage As String
    SKW_Quiet = True
    On Error GoTo Bad
    stage = "setup"
    prev = SKW_StandardsPath()
    SKW_SetStandardsPath std
    Set d = RemapBuild()
    d.Activate
    stage = "load"
    Load frmSKWRemap
    s = "brand: " & frmSKWRemap.TestBrand()
    stage = "rows"
    s = s & " ## lp: " & frmSKWRemap.TestRows("List Paragraph")
    stage = "pick"
    s = s & " ## pick: " & frmSKWRemap.TestPick("Bulleted by hand, level 4", "List Bullet 3")
    s = s & " ## apply: " & frmSKWRemap.TestApply("all", False) & " ## " & RemapState(d)
    stage = "normal"
    s = s & " ## normal: " & frmSKWRemap.TestRows("Normal")
    s = s & " ## nopick: " & frmSKWRemap.TestApply("all", False)
    s = s & " ## few: " & frmSKWRemap.TestPick("Not in a list", "Body Text") & " " & frmSKWRemap.TestAllStyles(False)
    s = s & " ## more: " & frmSKWRemap.TestAllStyles(True)
    s = s & " ## pick2: " & frmSKWRemap.TestPick("Not in a list", "Body Text")
    s = s & " ## apply2: " & frmSKWRemap.TestApply("text", False) & " ## " & RemapState(d)
    d.Undo 2
    s = s & " ## undone: " & RemapState(d)
    Unload frmSKWRemap
    SKW_SetStandardsPath prev
    d.Close SaveChanges:=0
    TW_RemapForm = s
    Exit Function
Bad:
    TW_RemapForm = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    Unload frmSKWRemap
    SKW_SetStandardsPath prev
    d.Close SaveChanges:=0
End Function

' 1.16.0: an effort's standards workbook laid over the Global Standards. arg: the Global workbook | the effort's.
Public Function TW_EffortStd(ByVal arg As String) As String
    Dim a() As String, s As String, prev As String, prevE As String
    SKW_Quiet = True
    a = Split(arg, "|")
    prev = SKW_StandardsPath(): prevE = SKW_EffortStdPath()
    SKW_SetEffortStdPath ""
    SKW_SetStandardsPath a(0)
    s = "before=" & SKW_ChapterDefault() & " lists=" & SKW_WbRows("List numbering").Count & " top=" & SKW_WbRows("Table types")(1)("cell margins: top") & " note=[" & SKW_EffortStdNote() & "]"
    s = s & " ## same: " & Replace(SKW_ChooseEffortStandards(a(0)), vbCr, " / ")
    s = s & " ## choose: " & Replace(SKW_ChooseEffortStandards(a(1)), vbCr, " / ")
    s = s & " ## after=" & SKW_ChapterDefault() & " lists=" & SKW_WbRows("List numbering").Count & " top=" & SKW_WbRows("Table types")(1)("cell margins: top") & _
        " figure=" & SKW_WbRows("Captions")(3)("separator") & " ## std: " & SKW_StdNote()
    s = s & " ## missing: " & Replace(SKW_ChooseEffortStandards(a(1) & ".none.xlsx"), vbCr, " / ") & " kept=" & (SKW_EffortStdPath() = a(1))
    s = s & " ## clear: " & SKW_ChooseEffortStandards("")
    s = s & " ## back=" & SKW_ChapterDefault() & " lists=" & SKW_WbRows("List numbering").Count & " path=[" & SKW_EffortStdPath() & "]"
    SKW_SetStandardsPath prev
    SKW_SetEffortStdPath prevE
    TW_EffortStd = s
End Function

' 1.78.0 (D119): the effort's rows for one volume, in a document that says it is that volume. arg: Global | effort's (its
' Figure caption's separator is a colon for Technical alone). Four documents, looked at in turn and back again.
Public Function TW_EffortVolume(ByVal arg As String) As String
    Dim a() As String, s As String, prev As String, prevE As String, d(1 To 4) As Document, i As Variant, said As Variant
    SKW_Quiet = True
    a = Split(arg, "|")
    prev = SKW_StandardsPath(): prevE = SKW_EffortStdPath()
    On Error GoTo Bad
    SKW_SetStandardsPath a(0)
    SKW_SetEffortStdPath a(1)
    said = Array("", "StationkeeperSetupKind=Technical", "StationkeeperSetupPart=Volume I Technical", "StationkeeperSetupPart=Volume II Management")
    For i = 1 To 4
        Set d(i) = Documents.Add
        If i > 1 Then d(i).CustomDocumentProperties.Add Name:=Split(said(i - 1), "=")(0), LinkToContent:=False, Type:=4, Value:=Split(said(i - 1), "=")(1)
    Next
    For Each i In Array(1, 2, 4, 3, 1)
        d(i).Activate
        s = s & i & ": figure=" & SKW_WbRows("Captions")(3)("separator") & " table=" & SKW_WbRows("Captions")(1)("separator") & " [" & SKW_EffortStdNote() & "] ## "
    Next
Tidy:
    On Error Resume Next
    For i = 1 To 4
        If Not d(i) Is Nothing Then d(i).Close 0
    Next
    SKW_SetStandardsPath prev
    SKW_SetEffortStdPath prevE
    TW_EffortVolume = s
    Exit Function
Bad:
    s = s & " ## ERROR: " & Err.Number & " " & Err.Description
    Resume Tidy
End Function

' ---------------------------------------------------------------------
' 1.17.0: capture into the Global Standards workbook. arg: a workbook with a Phrases sheet | one without.
' The workbooks are copies in the work folder, made fresh for each run.
' ---------------------------------------------------------------------
Private Function CapRowOf(ByVal sheet As String, ByVal keyName As String, ByVal want As String) As Object
    Dim r As Object
    For Each r In SKW_WbRows(sheet)
        If r.Exists(keyName) Then
            If LCase$(r(keyName)) = LCase$(want) Then Set CapRowOf = r: Exit Function
        End If
    Next
    Set CapRowOf = CreateObject("Scripting.Dictionary")
End Function

Private Function CapVal(ByVal r As Object, ByVal k As String) As String
    If r.Exists(k) Then CapVal = r(k) Else CapVal = "(none)"
End Function

' 1.52.0 (MC1): a capture kept for the effort, read back from its file in the effort's Stationkeeper Data folder: the
' entry whose key is want (the last one when there are several), its fields in lower case; a style's row cells beside them.
Private Function CapEntry(ByVal file As String, ByVal key As String, ByVal want As String) As Object
    Dim a As Variant, r As Object, k As Variant, hit As Object
    Set r = CreateObject("Scripting.Dictionary")
    For Each a In SKW_CapItems(file)
        If a.Exists(key) Then
            If LCase$(CStr(a(key))) = LCase$(want) Then Set hit = a
        End If
    Next
    If Not hit Is Nothing Then
        For Each k In hit.Keys
            If IsObject(hit(k)) Then
                If TypeName(hit(k)) = "Dictionary" Then
                    For Each a In hit(k).Keys
                        r(LCase$(CStr(a))) = CStr(hit(k)(a))
                    Next
                End If
            Else
                r(LCase$(CStr(k))) = CStr(hit(k))
            End If
        Next
    End If
    Set CapEntry = r
End Function

' 1.17.0, effort only since 1.52.0: arg is "<Global Standards workbook>|<a workbook with no sheets>|<the effort's
' Stationkeeper Data folder>". The checks read the list in use (the workbook here, no effort linked); captures go to the
' effort's files only, and the workbook is never written.
Public Function TW_Capture(ByVal arg As String) As String
    Dim a() As String, d As Object, s As String, prev As String, prevE As String, st As Object, lt As Object, r As Object, stage As String
    Dim j As String
    SKW_Quiet = True
    On Error GoTo Bad
    stage = "setup"
    a = Split(arg, "|")
    prev = SKW_StandardsPath(): prevE = SKW_EffortStdPath()
    SKW_SetEffortStdPath ""
    SKW_SetStandardsPath a(0)
    SKW_CapTestDir = a(2)
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Delete
    d.Content.InsertAfter "Section one" & vbCr & "Body in a custom style"
    Set st = d.Styles.Add("ZZ Body", wdStyleTypeParagraph)
    st.BaseStyle = d.Styles(wdStyleNormal).NameLocal
    st.Font.Name = "Arial": st.Font.Size = 10: st.Font.Bold = True
    st.ParagraphFormat.SpaceAfter = 6: st.ParagraphFormat.LeftIndent = 18
    d.Paragraphs(2).Style = st
    Set lt = d.ListTemplates.Add(OutlineNumbered:=True)
    lt.ListLevels(1).NumberFormat = "Section %1"
    lt.ListLevels(1).NumberStyle = wdListNumberStyleArabic
    lt.ListLevels(1).NumberPosition = 0
    lt.ListLevels(1).TextPosition = 54
    lt.ListLevels(1).LinkedStyle = d.Styles(wdStyleHeading1).NameLocal
    d.Paragraphs(1).Style = d.Styles(wdStyleHeading1)
    stage = "styles check"
    s = "before: styles=" & SKW_WbRows("Styles").Count & " phrases=" & SKW_WbRows("Phrases").Count & " headings=" & SKW_WbRows("Heading numbering").Count
    s = s & " ## check: " & SKW_CaptureStylesCheck("ZZ Body|Normal") & " fixable=" & SKW_Fixable & " ## " & ReportText()
    CloseReport
    d.Activate
    stage = "styles write"
    s = s & " ## write: " & SKW_CaptureStylesWrite("ZZ Body")
    Set r = CapEntry("styles_word.json", "name", "ZZ Body")
    s = s & " ## row: type=" & CapVal(r, "type") & " size=" & CapVal(r, "size (pt)") & " font=" & CapVal(r, "font") & _
        " bold=" & CapVal(r, "bold") & " based=" & CapVal(r, "based on") & " after=" & CapVal(r, "space after (pt)") & " status=" & CapVal(r, "status") & _
        " doc=" & (CapVal(r, "document") = d.Name) & " at=" & (Len(CapVal(r, "at")) = 23) & " styles=" & SKW_WbRows("Styles").Count
    s = s & " ## again: " & SKW_CaptureStylesWrite("ZZ Body")
    s = s & " ## recheck: " & SKW_CaptureStylesCheck("ZZ Body") & " ## " & ReportText()
    CloseReport
    d.Activate
    stage = "phrase"
    s = s & " ## phrase: " & SKW_CapturePhrase("game-changing", "avoid", "name the change", "Vague")
    Set r = CapEntry("phrases_word.json", "phrase", "game-changing")
    s = s & " ## prow: level=" & CapVal(r, "level") & " instead=" & CapVal(r, "use_instead") & " why=" & CapVal(r, "why") & " phrases=" & SKW_WbRows("Phrases").Count & _
        " tool=" & SKW_BannedPhrases().Count
    s = s & " ## dup: " & SKW_CapturePhrase("Game-Changing", "banned", "", "")
    s = s & " ## onlist: " & SKW_CapturePhrase("World-Class", "banned", "", "")
    s = s & " ## second: " & SKW_CapturePhrase("best-in-breed", "banned", "", "") & " count=" & SKW_CapItems("phrases_word.json").Count
    stage = "headings"
    s = s & " ## hcheck: " & SKW_CaptureHeadingsCheck() & " fixable=" & SKW_Fixable & " ## " & ReportText()
    CloseReport
    d.Activate
    s = s & " ## hwrite: " & SKW_CaptureHeadingsWrite()
    j = SKW_ReadUtf8(a(2) & "\headings_word.json")
    s = s & " ## hjson: h1=" & (InStr(j, """style"": ""Heading 1"", ""fmt"": ""1, 2, 3"", ""text"": ""Section %1"", ""number_at"": 0, ""text_at"": 0.75") > 0) & _
        " headings=" & SKW_WbRows("Heading numbering").Count & " h2=" & CapVal(CapRowOf("Heading numbering", "style", "Heading 2"), "text") & _
        " book=" & CapVal(CapRowOf("Heading numbering", "style", "Heading 1"), "text")
    stage = "no effort"
    SKW_CapTestDir = ""
    s = s & " ## noeffort: " & SKW_CapturePhrase("no-effort", "banned", "", "")
    SKW_SetStandardsPath prev
    SKW_SetEffortStdPath prevE
    d.Close SaveChanges:=0
    TW_Capture = s
    Exit Function
Bad:
    TW_Capture = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    SKW_CapTestDir = ""
    SKW_SetStandardsPath prev
    SKW_SetEffortStdPath prevE
    d.Close SaveChanges:=0
End Function

' 1.52.0 (MC1, his card 2026-12-20 17:34 MT "Update rows still as shipped"): a template's saved catalog holding an
' earlier release's title or category for a tool takes this release's; a title changed by hand stays; Lists goes once
' no row uses it. The catalog is put back as it was.
Public Function TW_AsShipped152() As String
    Dim m As Object, e As Object, s As String, v As Variant, before As String, i As Long, pinned As Boolean
    Set m = SK_LoadModel()
    before = SK_BuildXml(m)
    For Each e In m("entries")
        Select Case LCase$(e("run"))
            Case "skw_utils.converttoteamlist": e("title") = "Convert to Team List": e("category") = "Lists"
            Case "skw_text.typographysweep": e("category") = "Text"
            Case "skw_layout.keepwithnextaudit": e("title") = "Keep-With-Next Audit"
            Case "skw_utils.fitalltables": e("title") = "Fit Tables (ours)"
            Case "skw_lists.typedlistsfinder": e("category") = "Our lists"
            Case "skw_numbers.fixnumbers": e("title") = "Fix Numbers": e("category") = "Fields"
            Case "skw_fields.findbrokenreferences", "skw_fields.fieldcodereport": e("category") = "Fields"
        End Select
    Next
    Set e = SK_NewEntry("SKW_Fields.SafeUpdateAllFields")
    e("title") = "Safe Update All Fields": e("category") = "Fields": e("shown") = "1": e("found") = True
    m("entries").Add e
    For Each v In Array("SKW_Styles.RemoveUnusedCustomStyles", "SKW_Proof.ProofThisPC", "SKW_Proof.ProofThisDocumentStyles", "SKW_Proof.ProofAWorkbook", "SKW_Proof.ProofSharedWorkbook")
        Set e = SK_NewEntry(CStr(v))                       ' 1.71.0 (LU-7): rows an earlier release saved
        e("title") = "Old row": e("category") = IIf(InStr(v, "Proof") > 0, "Work PC proofs", "Styles"): e("shown") = "1": e("found") = True
        m("entries").Add e
    Next
    SK_AddUnique m("cats"), "Work PC proofs"
    SK_AddUnique m("cats"), "Lists"
    SK_AddUnique m("cats"), "Text"
    SK_AddUnique m("cats"), "Our lists"
    s = "saved: " & Split(SK_SaveModel(m, "self-test: as shipped"), vbCr)(0)
    Set m = SK_LoadModel()
    For Each e In m("entries")
        Select Case LCase$(e("run"))
            Case "skw_utils.converttoteamlist", "skw_text.typographysweep", "skw_layout.keepwithnextaudit", "skw_utils.fitalltables", "skw_lists.typedlistsfinder", "skw_numbers.fixnumbers", "skw_fields.findbrokenreferences", "skw_fields.fieldcodereport"
                s = s & " ## " & e("run") & "=" & e("title") & "/" & e("category")
        End Select
    Next
    For Each e In m("entries")
        If LCase$(e("run")) = "skw_fields.safeupdateallfields" Then s = s & " ## retired row still there"
        If LCase$(e("run")) = "skw_styles.removeunusedcustomstyles" Or LCase$(e("run")) Like "skw_proof.*" Then s = s & " ## old row still there: " & e("run")
    Next
    pinned = SK_IsPinned("SKW_Numbers.FixNumbers")      ' this person's own pin, put back below
    If pinned Then SK_TogglePin "SKW_Numbers.FixNumbers"
    s = s & " ## pins=" & SK_IsPinned("SKW_Numbers.FixNumbers")
    SK_TogglePin "SKW_Fields.SafeUpdateAllFields"
    s = s & "," & SK_IsPinned("SKW_Numbers.FixNumbers")
    SK_TogglePin "SKW_Numbers.FixNumbers"
    s = s & "," & SK_IsPinned("SKW_Numbers.FixNumbers") & "," & SK_IsPinned("SKW_Fields.SafeUpdateAllFields")
    If pinned Then SK_TogglePin "SKW_Numbers.FixNumbers"
    s = s & " ## cats:"
    For Each v In m("cats")
        If v = "Lists" Or v = "Text" Or v = "Our lists" Or v = "Technical Edit" Or v = "Work PC proofs" Then s = s & " [" & v & "]"
    Next
    For i = ThisDocument.CustomXMLParts.Count To 1 Step -1
        If ThisDocument.CustomXMLParts(i).NamespaceURI = SK_NS Then ThisDocument.CustomXMLParts(i).Delete
    Next
    ThisDocument.CustomXMLParts.Add before
    SK_SaveTemplate
    TW_AsShipped152 = s
End Function

' 1.18.0: add rows to the table at the cursor. A fictional 3 by 3 table: a bold header row, then two body rows.
Public Function TW_AddRows() As String
    Dim d As Object, t As Object, s As String, stage As String
    SKW_Quiet = True
    On Error GoTo Bad
    stage = "setup"
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Delete
    d.Content.InsertAfter "Before" & vbCr & "After"
    Set t = d.Tables.Add(d.Paragraphs(2).Range, 3, 3)
    t.Cell(1, 1).Range.Text = "Head": t.Cell(2, 1).Range.Text = "Body one": t.Cell(3, 1).Range.Text = "Body two"
    t.Rows(1).Range.Font.Bold = True
    t.Rows(3).Range.Font.Italic = True
    d.UndoClear
    stage = "outside"
    d.Paragraphs(1).Range.Select
    Selection.Collapse wdCollapseStart
    s = "outside: " & SKW_AddTableRows(2, True)
    stage = "end"
    t.Cell(2, 2).Range.Select
    Selection.Collapse wdCollapseStart
    s = s & " ## bad: " & SKW_AddTableRows(0, True) & " rows=" & t.Rows.Count
    s = s & " ## end: " & Replace(SKW_AddTableRows(4, True), vbCr, " / ") & " rows=" & t.Rows.Count & " cols=" & t.Columns.Count & _
        " last=[" & Replace(Replace(t.Cell(7, 1).Range.Text, vbCr, ""), Chr$(7), "") & "] italic=" & (t.Rows(7).Range.Font.Italic = True) & " third=" & Replace(Replace(t.Cell(3, 1).Range.Text, vbCr, ""), Chr$(7), "")
    d.Undo 1
    Set t = d.Tables(1)
    s = s & " ## undone: rows=" & t.Rows.Count
    stage = "below"
    t.Cell(1, 2).Range.Select
    Selection.Collapse wdCollapseStart
    s = s & " ## below: " & Replace(SKW_AddTableRows(2, False), vbCr, " / ") & " rows=" & t.Rows.Count & " second=[" & Replace(Replace(t.Cell(2, 1).Range.Text, vbCr, ""), Chr$(7), "") & _
        "] bold=" & (t.Rows(2).Range.Font.Bold = True) & " fourth=" & Replace(Replace(t.Cell(4, 1).Range.Text, vbCr, ""), Chr$(7), "")
    d.Close SaveChanges:=0
    TW_AddRows = s
    Exit Function
Bad:
    TW_AddRows = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    d.Close SaveChanges:=0
End Function

' 1.19.0: Style Cross-References. A fictional document: a heading with a bookmark, a sentence with a REF and
' a PAGEREF to it, and a table of contents (whose own page references must be left alone).
Private Function XrefState(ByVal d As Object) As String
    Dim f As Object, s As String, st As Object, nm As String
    For Each f In d.Fields
        If f.Type = wdFieldRef Or f.Type = wdFieldPageRef Then
            nm = "(mixed)"
            Set st = Nothing
            On Error Resume Next
            Set st = f.Result.CharacterStyle
            On Error GoTo 0
            If Not st Is Nothing Then nm = st.NameLocal
            s = s & " [" & IIf(f.Type = wdFieldRef, "REF", "PAGEREF") & " " & Replace(f.Result.Text, vbCr, "") & " | " & nm & " | " & _
                IIf(InStr(1, f.Code.Text, "CHARFORMAT", vbTextCompare) > 0, "C", "") & IIf(InStr(1, f.Code.Text, "MERGEFORMAT", vbTextCompare) > 0, "M", "") & "]"
        End If
    Next
    XrefState = Mid$(s, 2)
End Function

Public Function TW_Xref(ByVal std As String) As String
    Dim d As Object, s As String, prev As String, st As Object, r As Object, stage As String, br As Object
    SKW_Quiet = True
    On Error GoTo Bad
    stage = "setup"
    prev = SKW_StandardsPath()
    SKW_SetStandardsPath std
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Delete
    d.ActiveWindow.View.ShowFieldCodes = False
    d.Content.InsertAfter "Scope" & vbCr & "See  on page  for more." & vbCr & "Contents" & vbCr & "End"
    d.Paragraphs(1).Style = d.Styles(wdStyleHeading1)
    Set r = d.Paragraphs(1).Range
    r.MoveEnd wdCharacter, -1
    d.Bookmarks.Add "bk1", r
    Set st = d.Styles.Add("ZZ Xref", wdStyleTypeCharacter)
    st.Font.Italic = True
    Set r = d.Paragraphs(2).Range
    r.SetRange r.Start + 4, r.Start + 4
    r.Fields.Add r, wdFieldEmpty, "REF bk1 \h", True
    Set r = d.Paragraphs(2).Range
    r.SetRange r.End - 11, r.End - 11
    r.Fields.Add r, wdFieldEmpty, "PAGEREF bk1 \h", False
    Set r = d.Paragraphs(4).Range
    r.Collapse wdCollapseStart
    d.TablesOfContents.Add Range:=r, UseHeadingStyles:=True
    d.Fields.Update
    d.UndoClear
    stage = "check"
    s = "name=" & SKW_XrefStyleName() & " start: " & XrefState(d)
    s = s & " ## check: " & SKW_XrefStyleCheck("") & " fixable=" & SKW_Fixable & " ## " & ReportText()
    CloseReport
    d.Activate
    stage = "apply"
    s = s & " ## apply: " & Replace(SKW_XrefStyleApply(""), vbCr, " / ") & " ## " & XrefState(d)
    d.Undo 1
    s = s & " ## undone: " & XrefState(d)
    s = s & " ## again: " & Replace(SKW_XrefStyleApply(""), vbCr, " / ")
    stage = "update"
    Set br = d.Bookmarks("bk1").Range
    br.Text = "Scope and limits"
    d.Bookmarks.Add "bk1", br
    d.Fields.Update
    s = s & " ## updated: " & XrefState(d)
    s = s & " ## recheck: " & SKW_XrefStyleCheck("")
    stage = "refusals"
    s = s & " ## para: " & SKW_XrefStyleCheck("Heading 1") & " ## missing: " & SKW_XrefStyleCheck("No Such Style")
    SKW_SetStandardsPath prev
    d.Close SaveChanges:=0
    TW_Xref = s
    Exit Function
Bad:
    TW_Xref = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    SKW_SetStandardsPath prev
    d.Close SaveChanges:=0
End Function

' 1.20.0: Stationkeeper Admins. One workbook has no list (everyone sees the admin tools); the other lists two
' fictional people. The person at the PC is set by the test.
Private Function AdminState() As String
    Dim probe As String
    On Error Resume Next
    probe = Application.Run("SK_Macros.SK_MenuAdminProbe")
    If Err.Number <> 0 Then probe = "no menu here (" & Err.Number & ")"
    On Error GoTo 0
    AdminState = "admin=" & SKW_IsAdmin() & " hide=[" & SKW_AdminHiddenList() & "] note=" & SKW_AdminNote() & " menu{" & probe & "}"
End Function

Public Function TW_Admin(ByVal both As String) As String
    Dim p As Variant, prev As String, s As String, stage As String
    SKW_Quiet = True
    On Error GoTo Bad
    p = Split(both, "|")
    prev = SKW_StandardsPath()
    stage = "no list"
    SKW_TestUser = "Someone Else"
    SKW_SetStandardsPath CStr(p(0))
    s = "nolist: " & AdminState()
    stage = "not listed"
    SKW_SetStandardsPath CStr(p(1))
    s = s & " ## other: " & AdminState()
    s = s & " ## refused: phrase=" & SKW_CapturePhrase("zz admin test phrase", "Banned", "", "") & " styles=" & SKW_CaptureStylesWrite("") & " heads=" & SKW_CaptureHeadingsWrite()
    stage = "listed"
    SKW_TestUser = "avery fictional"
    s = s & " ## listed: " & AdminState()
    stage = "kept"
    s = s & " ## kept=" & (InStr(1, GetSetting(SKW_APP, "Admins", ThisDocument.Name, ""), "|Avery Fictional|Jordan Sample|") > 0)
    SKW_TestUser = ""
    SKW_SetStandardsPath prev
    TW_Admin = s
    Exit Function
Bad:
    TW_Admin = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    SKW_TestUser = ""
    On Error Resume Next
    SKW_SetStandardsPath prev
End Function

' ---------------------------------------------------------------------
' 1.22.0: a workbook says what it is on its Read me tab. arg: the work folder, holding the fixtures
' Global Standards (quick).xlsx (no Read me), Team book.xlsx (says Global Standards), Kestrel Effort Standards.xlsx,
' Osprey standards.xlsx (says Program Standards in one cell) and Standards with problems.xlsx.
' ---------------------------------------------------------------------
Public Function TW_Kinds(ByVal folder As String) As String
    Dim s As String, prev As String, prevE As String, prevK As String, stage As String, g As String
    SKW_Quiet = True
    On Error GoTo Bad
    prev = SKW_StandardsPath(): prevE = SKW_EffortStdPath()
    prevK = GetSetting(SKW_APP, "EffortKind", ThisDocument.Name, "")
    SKW_SetEffortStdPath ""
    g = folder & "\Global Standards (quick).xlsx"
    stage = "older global"
    s = "older: " & Replace(SKW_ChooseStandards(g), vbCr, " / ") & " kind=[" & SKW_StdKind() & "]"
    stage = "effort as global"
    s = s & " ## effort as global: " & Replace(SKW_ChooseStandards(folder & "\Kestrel Effort Standards.xlsx"), vbCr, " / ") & " kept=" & (SKW_StandardsPath() = g)
    stage = "program as global"
    s = s & " ## program as global: " & Replace(SKW_ChooseStandards(folder & "\Osprey standards.xlsx"), vbCr, " / ") & " kept=" & (SKW_StandardsPath() = g)
    stage = "global as effort"
    s = s & " ## global as effort: " & Replace(SKW_ChooseEffortStandards(folder & "\Team book.xlsx"), vbCr, " / ") & " kept=[" & SKW_EffortStdPath() & "]"
    stage = "effort"
    s = s & " ## effort: " & Replace(SKW_ChooseEffortStandards(folder & "\Kestrel Effort Standards.xlsx"), vbCr, " / ") & " word=" & GetSetting(SKW_APP, "EffortKind", ThisDocument.Name, "") & _
        " kind=[" & SKW_EffKind() & "] owner=[" & SKW_EffOwner() & "] std=" & SKW_StdNote()
    stage = "program"
    s = s & " ## program: " & Replace(SKW_ChooseEffortStandards(folder & "\Osprey standards.xlsx"), vbCr, " / ") & " word=" & GetSetting(SKW_APP, "EffortKind", ThisDocument.Name, "") & _
        " kind=[" & SKW_EffKind() & "] owner=[" & SKW_EffOwner() & "] std=" & SKW_StdNote() & " lists=" & SKW_WbRows("List numbering").Count
    stage = "clear"
    s = s & " ## clear: " & SKW_ChooseEffortStandards("") & " word=[" & GetSetting(SKW_APP, "EffortKind", ThisDocument.Name, "") & "]"
    stage = "says global"
    s = s & " ## says global: " & Replace(SKW_ChooseStandards(folder & "\Team book.xlsx"), vbCr, " / ") & " kind=[" & SKW_StdKind() & "]"
    stage = "names"
    s = s & " ## names: " & SKW_KindFromName("C:\x\Global Standards.xlsx") & "|" & SKW_KindFromName("C:\x\Kestrel Effort Formatting.xlsx") & "|" & _
        SKW_KindFromName("C:\x\Kestrel Effort Standards.xlsx") & "|" & SKW_KindFromName("C:\x\Osprey Program Standards.xlsx") & "|" & SKW_KindFromName("C:\x\Book1.xlsx") & "|"
    s = s & " ## names134: " & SKW_KindFromName("C:\x\Kestrel_Effort_Standards.xlsx") & "|" & SKW_KindFromName("C:\x\Osprey_Program_Standards.xlsx") & "|" & _
        SKW_NewWorkbookName("effort", "Kestrel") & "|" & SKW_NewWorkbookName("3", "Osprey Two") & "|" & SKW_NewWorkbookName("global", "Heron") & "|" & SKW_NewWorkbookName("team", "x") & "|"
    SKW_SetStandardsPath prev
    SKW_SetEffortStdPath prevE
    If Len(prevK) > 0 Then SaveSetting SKW_APP, "EffortKind", ThisDocument.Name, prevK
    TW_Kinds = s
    Exit Function
Bad:
    TW_Kinds = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    SKW_SetStandardsPath prev
    SKW_SetEffortStdPath prevE
End Function

' 1.22.0: Check This Workbook. arg: the work folder.
Public Function TW_CheckBook(ByVal folder As String) As String
    Dim s As String, stage As String, p As String, stamp As Date
    SKW_Quiet = True
    On Error GoTo Bad
    stage = "problems"
    p = folder & "\Standards with problems.xlsx"
    stamp = FileDateTime(p)
    s = "problems: " & SKW_CheckWorkbook(p) & " same=" & (FileDateTime(p) = stamp) & " ## " & ReportText()
    CloseReport
    stage = "app"
    s = s & " ## app: " & SKW_CheckWorkbook(folder & "\Global Standards (quick).xlsx") & " ## " & ReportText()
    CloseReport
    stage = "says"
    s = s & " ## says: " & SKW_CheckWorkbook(folder & "\Kestrel Effort Standards.xlsx")
    CloseReport
    stage = "missing"
    s = s & " ## missing: " & SKW_CheckWorkbook(folder & "\no such workbook.xlsx")
    TW_CheckBook = s
    Exit Function
Bad:
    TW_CheckBook = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
End Function

' ---------------------------------------------------------------------
' 1.23.0: an effort's workbook found by the folder of the document in front. arg: the Global Standards
' workbook | the folder "Find" that test.ps1 laid out:
'   Kestrel\Kestrel Effort Standards.xlsx, Kestrel\Volume 1\Drafts\   Osprey\Osprey standards.xlsx
'   Two\ (both of those)   Older\Fictional Effort Formatting.xlsx   None\   Deep\(the Kestrel workbook)\a\b\c\d\
' ---------------------------------------------------------------------
Private Function FindCase(ByVal folder As String) As String
    Dim d As Object, p As String, s As String
    Set d = Documents.Add
    If Len(folder) > 0 Then
        p = folder & "\Find test.docx"
        d.SaveAs2 FileName:=p, FileFormat:=wdFormatXMLDocument, AddToRecentFiles:=False
    End If
    d.Activate
    SKW_FindReset
    s = "use=[" & Mid$(SKW_EffortStdInUse(), InStrRev(SKW_EffortStdInUse(), "\") + 1) & "] line=[" & SKW_EffortFoundLine() & "] lists=" & SKW_WbRows("List numbering").Count & " std=" & SKW_StdNote()
    d.Close SaveChanges:=0
    If Len(p) > 0 Then Kill p
    FindCase = s
End Function

Public Function TW_FindEffort(ByVal arg As String) As String
    Dim a() As String, s As String, prev As String, prevE As String, prevK As String, stage As String, base As String, kp As String
    SKW_Quiet = True
    On Error GoTo Bad
    a = Split(arg, "|")
    base = a(1)
    prev = SKW_StandardsPath(): prevE = SKW_EffortStdPath()
    prevK = GetSetting(SKW_APP, "EffortKind", ThisDocument.Name, "")
    SKW_SetEffortStdPath ""
    SKW_SetStandardsPath a(0)
    kp = base & "\Kestrel\Kestrel Effort Standards.xlsx"
    On Error Resume Next
    DeleteSetting SKW_APP, "BookKind", LCase$(kp)
    On Error GoTo Bad
    stage = "unsaved"
    s = "unsaved: " & FindCase("")
    stage = "two above"
    s = s & " ## two above: " & FindCase(base & "\Kestrel\Volume 1\Drafts") & " kept=" & (Len(GetSetting(SKW_APP, "BookKind", LCase$(kp), "")) > 0)
    stage = "program"
    s = s & " ## program: " & FindCase(base & "\Osprey")
    stage = "two"
    s = s & " ## two: " & FindCase(base & "\Two")
    stage = "older"
    s = s & " ## older: " & FindCase(base & "\Older")
    stage = "none"
    s = s & " ## none: " & FindCase(base & "\None")
    stage = "deep"
    s = s & " ## deep: " & FindCase(base & "\Deep\a\b\c\d")
    stage = "pointed"
    SKW_ChooseEffortStandards base & "\Osprey\Osprey standards.xlsx"
    s = s & " ## pointed: " & FindCase(base & "\Kestrel\Volume 1\Drafts")
    stage = "cleared"
    s = s & " ## cleared: " & SKW_ChooseEffortStandards("")
    SKW_SetStandardsPath prev
    SKW_SetEffortStdPath prevE
    If Len(prevK) > 0 Then SaveSetting SKW_APP, "EffortKind", ThisDocument.Name, prevK
    TW_FindEffort = s
    Exit Function
Bad:
    TW_FindEffort = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    SKW_SetStandardsPath prev
    SKW_SetEffortStdPath prevE
End Function

' ---------------------------------------------------------------------
' 1.24.0: the plain column names read beside the older ones; an effort's lists laid over the Global Standards;
' a Draft phrase not flagged; Fonts allowed told apart by Name and Used for. arg: a folder holding
'   Heron Standards (old names).xlsx, Heron Standards (new names).xlsx, Heron Effort Standards.xlsx
' ---------------------------------------------------------------------
Private Function DumpStd() As String
    Dim s As String, ty As Object, roles As Object, ro As Object, rk As Variant, f As Variant, r As Object
    For Each ty In SKW_TableTypes()
        s = s & "{" & ty("type") & " w=" & ty("width percent") & " al=" & ty("table align") & " m=" & ty("margins pt")
        Set roles = SKW_TableRoles(ty("type"))
        For Each rk In Array("caption", "header", "header2", "divider", "long text", "subtotal", "total", "notes")
            Set ro = roles(rk)
            If ro("absent") = "yes" Then
                s = s & " " & rk & ":absent"
            Else
                s = s & " " & rk & ":"
                For Each f In Array("paragraph style", "align", "vertical", "shading", "bold", "italic", "font", "size", "color", "before", "after", "left pt", "right pt", "repeat")
                    s = s & ro(f) & ","
                Next
                For Each f In Array("edge top", "edge bottom", "edge left", "edge right", "edge inside v")
                    s = s & SKW_EdgeParts(ro(f)) & ","
                Next
            End If
        Next
        s = s & "}"
    Next
    For Each r In SKW_WbRows("Heading numbering")
        s = s & " H:" & r("style") & "," & r("fmt") & "," & r("text") & "," & r("number at") & "," & r("text at")
    Next
    For Each r In SKW_WbRows("List numbering")
        s = s & " L:" & r("style") & "," & r("fmt") & "," & r("text") & "," & r("level")
    Next
    DumpStd = s
End Function

Private Function PhraseNames() As String
    Dim d As Object, s As String
    For Each d In SKW_BannedPhrases()
        s = s & IIf(Len(s) > 0, ";", "") & d("phrase")
    Next
    PhraseNames = s
End Function

Public Function TW_NewNames(ByVal folder As String) As String
    Dim s As String, prev As String, prevE As String, stage As String, a As String, b As String, oldP As String, newP As String, effP As String
    Dim ty As Object, r As Object, rows As New Collection, row As Object, nA As Long, nC As Long, nS As Long, e As String, cp As String, lim As String
    SKW_Quiet = True
    On Error GoTo Bad
    prev = SKW_StandardsPath(): prevE = SKW_EffortStdPath()
    oldP = folder & "\Heron Standards (old names).xlsx"
    newP = folder & "\Heron Standards (new names).xlsx"
    effP = folder & "\Heron Effort Standards.xlsx"
    SKW_SetEffortStdPath ""
    stage = "old"
    SKW_SetStandardsPath oldP
    a = DumpStd()
    s = "phrases=[" & PhraseNames() & "]"
    stage = "new"
    SKW_SetStandardsPath newP
    b = DumpStd()
    For Each ty In SKW_TableTypes()
        e = e & ty("type") & "=" & ty("rows may break across pages") & ";"
    Next
    s = s & " same=" & (a = b) & " len=" & Len(a) & " breaks=[" & e & "] old=[" & a & "]"
    If a <> b Then s = s & " new=[" & b & "]"
    stage = "edges"
    s = s & " ## edges: " & SKW_EdgeParts("[0.5, ""8EA9DB""]") & " " & SKW_EdgeParts("0.5, 8EA9DB") & " " & SKW_EdgeParts("") & " " & SKW_EdgeParts("none") & " [" & SKW_EdgeParts("thick") & "]"
    stage = "write"
    cp = folder & "\Heron written.xlsx"
    FileCopy newP, cp
    Set row = CreateObject("Scripting.Dictionary")
    row("Name") = "Heading 1": row("Style") = "Heading 1": row("Fmt") = "upperRoman": row("Text") = "%1": row("Number at") = 0.1: row("Text at") = 0.6
    rows.Add row
    e = SKW_BookWriteTo(cp, "Heading numbering", "Style", rows, True, nA, nC, nS)
    SKW_SetStandardsPath cp
    s = s & " ## write: [" & e & "] added=" & nA & " changed=" & nC
    For Each r In SKW_WbRows("Heading numbering")
        If r("style") = "Heading 1" Then s = s & " now=" & r("number format") & "," & r("number at (in)") & "," & r("text at (in)")
    Next
    stage = "effort"
    SKW_SetStandardsPath oldP
    SKW_SetEffortStdPath effP
    For Each r In SKW_Rows("Page limits")
        lim = lim & r("heading") & "=" & r("max pages") & ";"
    Next
    s = s & " ## effort: phrases=[" & PhraseNames() & "] placeholders=" & SKW_Placeholders().Count & ":" & SKW_Placeholders()(1) & _
        " ignore=" & SKW_Column("Ignore", "Text").Count & " limits=[" & lim & "] fonts=" & SKW_Rows("Fonts allowed").Count & " std=" & SKW_StdNote()
    SKW_SetEffortStdPath ""
    stage = "check"
    s = s & " ## check new: " & SKW_CheckWorkbook(newP) & " ## " & ReportText()
    CloseReport
    s = s & " ## check effort: " & SKW_CheckWorkbook(effP)
    CloseReport
    SKW_SetStandardsPath prev
    SKW_SetEffortStdPath prevE
    TW_NewNames = s
    Exit Function
Bad:
    TW_NewNames = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    SKW_SetStandardsPath prev
    SKW_SetEffortStdPath prevE
End Function

' ---------------------------------------------------------------------
' 1.25.0: New Workbook and Add a Read Me Tab. arg: a folder holding copies of three workbooks with no Read me tab.
' ---------------------------------------------------------------------
' Every tab of a workbook: its name, how many columns, the first and last column name and its rows; then whether
' each tab's columns are the ones the layout lists for that kind (kind "" skips that).
Private Function BookShape(ByVal p As String, ByVal kind As String) As String
    Dim xl As Object, wb As Object, ws As Object, s As String, lastC As Long, c As Long, got As String, nOk As Long, nTabs As Long, bad As String
    On Error GoTo Bad
    Set xl = CreateObject("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    Set wb = xl.Workbooks.Open(FileName:=p, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
    s = "first=" & wb.Worksheets(1).Name & " tabs=" & wb.Worksheets.Count
    For Each ws In wb.Worksheets
        If LCase$(ws.Name) = "read me" Then
            s = s & " readme=[" & ws.Range("A1").Value & "|" & ws.Range("B1").Value & "|" & ws.Range("A2").Value & "|" & ws.Range("B2").Value & "|" & ws.Range("A4").Value & "]"
        ElseIf ws.Name = SKW_ALLOWED_TAB Then
            s = s & " allowed=" & ws.Index             ' 1.76.0: read closely by TW_Refuses176
        ElseIf Len(kind) > 0 Then
            lastC = LastHeader(ws)
            got = ""
            For c = 1 To lastC
                got = got & IIf(c > 1, "|", "") & CStr(ws.Cells(1, c).Value)
            Next
            nTabs = nTabs + 1
            If got = SKW_BookColumns(ws.Name, kind) And ws.UsedRange.Rows.Count = 1 Then
                nOk = nOk + 1
            Else
                bad = bad & ws.Name & ";"
            End If
            s = s & " {" & ws.Name & ":" & lastC & IIf(ws.UsedRange.Columns.Count <> lastC, "!" & ws.UsedRange.Columns.Count, "") & "}"
        End If
    Next
    If Len(kind) > 0 Then s = s & " match=" & nOk & " of " & nTabs & " bad=[" & bad & "]"
    wb.Close False
    xl.Quit
    BookShape = s
    Exit Function
Bad:
    BookShape = s & " SHAPE ERROR " & Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    If Not xl Is Nothing Then xl.Quit
End Function

' One tab closely: the first four column names, whether the ID is out of sight, how many columns are folded, and two drop-downs.
Private Function TabDetail(ByVal p As String, ByVal tabName As String, ByVal colA As String, ByVal colB As String) As String
    Dim xl As Object, wb As Object, ws As Object, s As String, lastC As Long, c As Long, nHid As Long, f As String
    On Error GoTo Bad
    Set xl = CreateObject("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    Set wb = xl.Workbooks.Open(FileName:=p, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
    Set ws = wb.Worksheets(tabName)
    lastC = LastHeader(ws)
    s = "cols=" & lastC & " starts=" & ws.Cells(1, 1).Value & "|" & ws.Cells(1, 2).Value & "|" & ws.Cells(1, 3).Value & "|" & ws.Cells(1, 4).Value & " idHidden=" & ws.Columns(1).Hidden
    For c = 1 To lastC
        If ws.Columns(c).Hidden Then nHid = nHid + 1
        If CStr(ws.Cells(1, c).Value) = colA Or CStr(ws.Cells(1, c).Value) = colB Then
            f = ""
            On Error Resume Next
            f = ws.Cells(2, c).Validation.Formula1
            If Left$(f, 1) = "=" Then f = WordsAt(wb, f)     ' 1.76.0: a choice's words are on the Allowed values tab
            On Error GoTo Bad
            s = s & " " & CStr(ws.Cells(1, c).Value) & "=[" & f & "]" & IIf(ws.Columns(c).Hidden, "folded", "open")
        End If
    Next
    s = s & " hidden=" & nHid
    wb.Close False
    xl.Quit
    TabDetail = s
    Exit Function
Bad:
    TabDetail = s & " DETAIL ERROR " & Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    If Not xl Is Nothing Then xl.Quit
End Function

' The words in the range a drop-down reads, as a,b,c.
Private Function WordsAt(ByVal wb As Object, ByVal f As String) As String
    Dim c As Object, p As Long
    p = InStr(f, "!")
    For Each c In wb.Worksheets(Replace(Mid$(f, 2, p - 2), "'", "")).Range(Mid$(f, p + 1)).Cells
        WordsAt = WordsAt & IIf(Len(WordsAt) > 0, ",", "") & CStr(c.Value)
    Next
End Function

' The last column with a name in row 1. End(xlToLeft) passes over folded columns, so the cells are read.
Private Function LastHeader(ByVal ws As Object) As Long
    Dim c As Long
    For c = 1 To ws.UsedRange.Columns.Count + 1
        If Len(Trim$(CStr(ws.Cells(1, c).Value))) > 0 Then LastHeader = c
    Next
End Function

Private Function FirstLine(ByVal s As String) As String
    If InStr(s, vbCr) > 0 Then FirstLine = Left$(s, InStr(s, vbCr) - 1) Else FirstLine = s
End Function

Public Function TW_NewBook(ByVal folder As String) As String
    Dim s As String, prev As String, prevE As String, stage As String, g As String, e As String, q As String, f As String, co As String
    Dim rows As New Collection, row As Object, r As Object, nA As Long, nC As Long, nS As Long, er As String, nLooks As Long, full As String
    SKW_Quiet = True
    On Error GoTo Bad
    prev = SKW_StandardsPath(): prevE = SKW_EffortStdPath()
    SKW_SetEffortStdPath ""
    g = folder & "\Global Standards.xlsx"
    e = folder & "\Kite Effort Standards.xlsx"
    q = folder & "\Global Standards (quick).xlsx"
    f = folder & "\Fictional Effort Formatting.xlsx"
    co = folder & "\Company Standards (app format 2).xlsx"
    stage = "make"
    full = SKW_NewWorkbook(folder & "\Global Standards", "Global Standards", "Heron")
    s = "g: " & Replace(full, vbCr, " / ")
    s = s & " ## again: " & SKW_NewWorkbook(g, "global", "Heron")
    s = s & " ## e: " & FirstLine(SKW_NewWorkbook(e, "effort", "Kite"))
    s = s & " ## noname: " & SKW_NewWorkbook(folder & "\x.xlsx", "program", "")
    s = s & " ## nokind: " & SKW_NewWorkbook(folder & "\x.xlsx", "team", "x")
    s = s & " ## nofolder: " & SKW_NewWorkbook(folder & "\No such folder\x.xlsx", "global", "") & " x=" & Len(Dir$(folder & "\x.xlsx"))
    stage = "shape"
    s = s & " ## shape g: " & BookShape(g, "Global Standards")
    s = s & " ## shape e: " & BookShape(e, "Effort Standards")
    s = s & " ## styles e: " & TabDetail(e, "Styles", "Status", "Line rule")
    s = s & " ## types g: " & TabDetail(g, "Table types", "Has header row", "Alignment")
    stage = "read"
    SKW_SetStandardsPath g
    s = s & " ## read: kind=" & SKW_StdKind() & " tabs=" & SKW_Workbook().Count & " looks=" & SKW_WbRows("Table looks").Count
    SKW_SetEffortStdPath e
    s = s & " eff=" & SKW_EffKind() & "/" & SKW_EffOwner() & " std=" & SKW_StdNote()
    SKW_SetEffortStdPath ""
    stage = "write"
    Set row = CreateObject("Scripting.Dictionary")
    row("Name") = "Heading 1": row("Style") = "Heading 1": row("Fmt") = "decimal": row("Text") = "%1": row("Number at") = 0: row("Text at") = 0.5
    rows.Add row
    er = SKW_BookWriteTo(g, "Heading numbering", "Style", rows, True, nA, nC, nS)
    SKW_SetStandardsPath ""
    SKW_SetStandardsPath g
    s = s & " ## write: [" & er & "] added=" & nA
    For Each r In SKW_WbRows("Heading numbering")
        s = s & " row=" & r("name") & "," & r("style") & "," & r("number format") & "," & r("number text") & "," & r("text at (in)") & ",id=[" & r("id") & "]"
    Next
    ' The same text written into a plain cell of an older workbook: the writer keeps it as text.
    Set rows = New Collection
    Set row = CreateObject("Scripting.Dictionary")
    row("Name") = "Heading 2": row("Style") = "Heading 2": row("Fmt") = "decimal": row("Text") = "%1.%2"
    rows.Add row
    Set row = CreateObject("Scripting.Dictionary")
    row("Name") = "ZZ Level One": row("Style") = "ZZ Level One": row("Fmt") = "decimal": row("Text") = "%1"
    rows.Add row
    er = SKW_BookWriteTo(co, "Heading numbering", "Style", rows, True, nA, nC, nS)
    SKW_SetStandardsPath co
    s = s & " hand=" & er
    For Each r In SKW_WbRows("Heading numbering")
        If r("style") = "Heading 2" Then s = s & r("text") & "/"
        If r("style") = "ZZ Level One" Then s = s & r("text")
    Next
    SKW_SetStandardsPath g
    stage = "check"
    s = s & " ## check g: " & SKW_CheckWorkbook(g)
    CloseReport
    s = s & " ## check e: " & SKW_CheckWorkbook(e)
    CloseReport
    stage = "readme"
    SKW_SetStandardsPath q
    nLooks = SKW_WbRows("Table looks").Count
    s = s & " ## add nokind: " & SKW_AddReadMe(co, "", "")
    s = s & " ## add g: " & SKW_AddReadMe(q, "", "Heron")
    SKW_SetStandardsPath ""
    SKW_SetStandardsPath q
    s = s & " ## after: kind=" & SKW_StdKind() & " looks " & nLooks & "=" & SKW_WbRows("Table looks").Count & " " & BookShape(q, "")
    s = s & " ## add again: " & SKW_AddReadMe(q, "", "")
    s = s & " ## add e: " & SKW_AddReadMe(f, "", "Fictional")
    s = s & " ## add named: " & SKW_AddReadMe(co, "program", "Osprey") & " " & BookShape(co, "")
    s = s & " ## check q: " & SKW_CheckWorkbook(q) & " ## " & ReportText()
    CloseReport
    SKW_SetStandardsPath prev
    SKW_SetEffortStdPath prevE
    TW_NewBook = s
    Exit Function
Bad:
    TW_NewBook = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    SKW_SetStandardsPath prev
    SKW_SetEffortStdPath prevE
End Function

' 1.26.0: a choice in Word's words and the same choice in an older word mean the same; letter case tells the
' roman and letter formats apart; a word that is not known is never the same; List numbering knows its inch names.
Public Function TW_Choices() As String
    Dim s As String, v As Variant
    For Each v In Array("both|Justified", "center|Centered", "left|Left", "right|Right", "both|Left")
        s = s & "al:" & v & "=" & SKW_SameChoice("Styles", "Alignment", Split(v, "|")(0), Split(v, "|")(1)) & " "
    Next
    For Each v In Array("exact|Exactly", "atLeast|At least", "|Multiple", "exact|At least")
        s = s & "lr:" & v & "=" & SKW_SameChoice("Styles", "Line rule", Split(v, "|")(0), Split(v, "|")(1)) & " "
    Next
    For Each v In Array("decimal|1, 2, 3", "upperRoman|I, II, III", "lowerRoman|i, ii, iii", "upperLetter|A, B, C", _
            "lowerLetter|a, b, c", "bullet|Bullet", "upperRoman|i, ii, iii", "I, II, III|i, ii, iii", "decimal|1,2,3", "odd|odd")
        s = s & "fm:" & v & "=" & SKW_SameChoice("Heading numbering", "Fmt", Split(v, "|")(0), Split(v, "|")(1)) & " "
    Next
    s = s & "old:" & SKW_ChoiceOld("Alignment", "Justified") & "," & SKW_ChoiceOld("Line rule", "At least") & ",[" & SKW_ChoiceOld("Line rule", "Multiple") & "]," & SKW_ChoiceOld("Fmt", "I, II, III") & "," & SKW_ChoiceOld("Font", "Arial") & " "
    s = s & "nn:" & SKW_NewNames("List numbering")
    TW_Choices = s
End Function

' 1.27.0: an effort's workbook names a table type of its own whose header look holds only the effort's change (a fill
' and a line taken away). It is laid over the Global header look, as the app does. arg: a folder holding copies of
' "Heron Standards (new names).xlsx" and "Heron Effort Standards (type look).xlsx".
Public Function TW_TypeLook(ByVal folder As String) As String
    Dim s As String, prev As String, prevE As String, stage As String
    SKW_Quiet = True
    On Error GoTo Bad
    prev = SKW_StandardsPath(): prevE = SKW_EffortStdPath()
    stage = "global"
    SKW_SetStandardsPath folder & "\Heron Standards (new names).xlsx"
    SKW_SetEffortStdPath ""
    s = "global=[" & DumpStd() & "]"
    stage = "effort"
    SKW_SetEffortStdPath folder & "\Heron Effort Standards (type look).xlsx"
    s = s & " ## effort=[" & DumpStd() & "] ## std=" & SKW_StdNote()
    SKW_SetStandardsPath prev
    SKW_SetEffortStdPath prevE
    TW_TypeLook = s
    Exit Function
Bad:
    TW_TypeLook = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    SKW_SetStandardsPath prev
    SKW_SetEffortStdPath prevE
End Function

' ---------------------------------------------------------------------
' 1.30.0: the forms agreed 2026-12-03 (shared shapes point 4), read with the older forms; nothing new is written.
' ---------------------------------------------------------------------
Private Function TabsOf(ByVal spec As String) As String
    Dim bad As String, out As String
    out = SKW_TabStopsRead(spec, bad)
    TabsOf = "[" & out & "]" & IIf(Len(bad) > 0, "bad{" & bad & "}", "")
End Function

Private Function BorderOf(ByVal spec As String) As String
    Dim bad As String, out As String
    out = SKW_BorderRead(spec, bad)
    BorderOf = "[" & out & "]" & IIf(Len(bad) > 0, "bad{" & bad & "}", "")
End Function

Private Function CustomTabCount(ByVal rg As Object) As Long
    Dim t As Object
    For Each t In rg.ParagraphFormat.TabStops
        If t.CustomTab Then CustomTabCount = CustomTabCount + 1
    Next
End Function

Private Function CustomStopsText(ByVal rg As Object) As String
    Dim t As Object
    For Each t In rg.ParagraphFormat.TabStops
        If t.CustomTab Then CustomStopsText = CustomStopsText & " " & Round(t.Position, 2) & "/" & t.Alignment & "/" & t.Leader
    Next
End Function

Public Function TW_Forms() As String
    Dim s As String, v As Variant, d As Object, rg As Object, n As Long, stage As String
    On Error GoTo Bad
    stage = "tabs"
    s = "tabs:" & TabsOf("0.5; 3.25 Center; 6.5 Right Dots") & " " & TabsOf("Clear 0.5; 1 Decimal Dashes; 2 Bar Line") & " " & _
        TabsOf("6.5 RIGHT dots") & " old:" & TabsOf("0.5; 1.25") & " " & TabsOf("1") & " " & TabsOf("6.5 right dots; 0.5") & " " & _
        TabsOf("[[468.0, ""right"", ""dot""], [36, ""left"", ""none""], [72, ""clear"", ""none""]]") & " blank:" & TabsOf("") & " ## "
    s = s & "badtabs:" & TabsOf("6.5 Rigth") & " " & TabsOf("30 Left") & " " & TabsOf("x; 1") & " " & TabsOf("Clear 0.5 Right") & " ## "
    stage = "borders"
    s = s & "borders:" & BorderOf("0.5, 1F3864") & " " & BorderOf("0.5, 1f3864, Double, 4") & " " & BorderOf("0.5, Automatic, dash dot dot") & _
        " old:" & BorderOf("1 1F3864") & " " & BorderOf("[0.5, ""8EA9DB""]") & " " & BorderOf("None") & " " & BorderOf("none") & " blank:" & BorderOf("") & " ## "
    s = s & "badborders:" & BorderOf("0.6, 1F3864") & " " & BorderOf("0.5, blue") & " " & BorderOf("0.5, 1F3864, Wavy") & " " & BorderOf("0.5") & " " & BorderOf("0.5, 1F3864, Single, 40") & " ## "
    stage = "words"
    For Each v In Array("Styles|Type|paragraph", "Styles|Type|LIST", "Styles|Type|numbering", "Styles|Type|Paragrph", "Styles|Outline level|level 3", _
            "Styles|Outline level|Body text", "Styles|Outline level|3", "Styles|Superscript or subscript|subscript", "Styles|Theme font|+Body", _
            "Styles|Theme font|headings", "Table looks|Vertical alignment|middle", "Table looks|Valign|top", "Page setups|Orientation|landscape", _
            "Table types|Caption position|below", "Captions|Separator|-", "Captions|Separator|em dash", "Page numbering|Separator|:", _
            "Phrases|Level|avoid", "Phrases|Level|Sometimes", "Styles|Font|Arial", "List numbering|Level|2", "Styles|Type|")
        s = s & Split(v, "|")(1) & "=" & SKW_ChoiceWord(Split(v, "|")(0), Split(v, "|")(1), Split(v, "|")(2)) & "; "
    Next
    s = s & "## same:" & SKW_SameChoice("Styles", "Type", "paragraph", "Paragraph") & "," & SKW_SameChoice("Styles", "Type", "paragraph", "Character") & "," & _
        SKW_SameChoice("Captions", "Separator", "-", "Hyphen") & "," & SKW_SameChoice("List numbering", "Level", "1", "1") & "," & SKW_SameChoice("Styles", "Alignment", "both", "Justified")
    s = s & " old:" & SKW_ChoiceOld("Type", "Paragraph") & "," & SKW_ChoiceOld("Outline level", "Level 3") & "," & SKW_ChoiceOld("Alignment", "Justified")
    s = s & " ## sep:" & SKW_SepText("Hyphen") & "," & SKW_SepText("period") & "," & SKW_SepText("Colon") & "," & AscW(SKW_SepText("Em dash")) & "," & _
        AscW(SKW_SepText("En dash")) & "," & AscW(SKW_SepText(ChrW$(8209))) & ",[" & SKW_SepText("") & "]," & SKW_SepText("slash") & " ## "
    stage = "put"
    Set d = Documents.Add(Visible:=False)
    d.Content.Text = "One" & vbTab & "two" & vbTab & "three"
    Set rg = d.Paragraphs(1).Range
    n = SKW_SetTabStops(rg, "0.5; 3.25 Center; 6.5 Right Dots")
    ' Word lists its own default stops after the custom ones: only the custom stops are counted.
    s = s & "put:" & n & "=" & CustomTabCount(rg) & CustomStopsText(rg)
    n = SKW_SetTabStops(rg, "1")
    s = s & " old:" & n & "=" & CustomTabCount(rg) & CustomStopsText(rg)
    n = SKW_SetTabStops(rg, "")
    s = s & " blank:" & n & "=" & CustomTabCount(rg)
    d.Close SaveChanges:=0
    TW_Forms = s
    Exit Function
Bad:
    TW_Forms = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    If Not d Is Nothing Then d.Close SaveChanges:=0
End Function

' arg: a folder holding a copy of "Forms 1.30.0.xlsx". The workbook is chosen as the Global Standards for the phrase
' levels and the caption separator, then checked by Check This Workbook.
Public Function TW_FormsBook(ByVal folder As String) As String
    Dim s As String, stage As String, prev As String, p As String, r As Object, stamp As Date, sd As String
    SKW_Quiet = True
    On Error GoTo Bad
    prev = SKW_StandardsPath()
    p = folder & "\Forms 1.30.0.xlsx"
    stage = "choose"
    SKW_SetStandardsPath p
    stage = "phrases"
    s = "levels=["
    For Each r In SKW_BannedPhrases()
        s = s & r("phrase") & ":" & r("rule id") & ";"
    Next
    stage = "chapter"
    sd = SKW_ChapterDefault()
    s = s & "] chapter=" & Split(sd, "|")(0) & "|" & AscW(Split(sd, "|")(1))
    SKW_SetStandardsPath prev
    stage = "check"
    stamp = FileDateTime(p)
    s = s & " ## check: " & SKW_CheckWorkbook(p) & " same=" & (FileDateTime(p) = stamp) & " ## " & ReportText()
    CloseReport
    TW_FormsBook = s
    Exit Function
Bad:
    TW_FormsBook = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    SKW_SetStandardsPath prev
End Function

' 1.31.0: Capture Styles writes the forms agreed 2026-12-03, as Stationkeeper 4.109.0 writes them. arg: a folder, and
' a copy of "Global Standards (capture).xlsx" (a workbook with few columns), joined with |. A new Global Standards
' workbook is made in the folder (every column, the new drop-downs), three fictional styles are captured into it, and
' each cell is read back by the macros' own readers. The document's style XML and the cells are left in the folder,
' so the same style can be read by Stationkeeper's code and compared (G7).
Public Function TW_CaptureForms(ByVal arg As String) As String
    Dim a() As String, d As Object, s As String, prev As String, prevE As String, st As Object, r As Object, stage As String
    Dim book As String, nm As Variant, c As Variant, cells As String, k As Variant, v As String
    SKW_Quiet = True
    On Error GoTo Bad
    stage = "setup"
    a = Split(arg, "|")
    prev = SKW_StandardsPath(): prevE = SKW_EffortStdPath()
    SKW_SetEffortStdPath ""
    book = a(0) & "\Forms Capture.xlsx"
    If Len(Dir$(book)) > 0 Then Kill book
    s = "new: " & SKW_NewWorkbook(book, "Global Standards", "Heron")
    s = s & " ## lists: " & TabDetail(book, "Styles", "Type", "Outline level") & " | " & TabDetail(book, "Styles", "Superscript or subscript", "Theme font") & _
        " | " & TabDetail(book, "Table looks", "Vertical alignment", "Tab stops") & " | " & TabDetail(book, "Table types", "Caption position", "Alignment") & _
        " | " & TabDetail(book, "Captions", "Separator", "Label") & " | " & TabDetail(book, "Page numbering", "Separator", "Starts at") & _
        " | " & TabDetail(book, "Phrases", "Level", "Phrase") & " | " & TabDetail(book, "List numbering", "Level", "List") & " | " & TabDetail(book, "Page setups", "Orientation", "Name")
    SKW_SetStandardsPath book
    ' A new workbook has no rows, and Capture asks for a workbook that holds some: one row is written first.
    Dim seed As New Collection, sr As Object, nA As Long, nC As Long, nS As Long
    Set sr = CreateObject("Scripting.Dictionary")
    sr("Name") = "ZZ Seed": sr("Status") = "Approved": sr("Font") = "Arial"
    seed.Add sr
    s = s & " ## seed: [" & SKW_BookWriteTo(book, "Styles", "Name", seed, False, nA, nC, nS) & "] added=" & nA
    stage = "styles"
    ' 1.52.0 (MC1): Capture Styles keeps the rows for the effort (styles_word.json), every value under its column's name.
    If Len(Dir$(a(0) & "\Stationkeeper Data", vbDirectory)) = 0 Then MkDir a(0) & "\Stationkeeper Data"
    If Len(Dir$(a(0) & "\Stationkeeper Data\styles_word.json")) > 0 Then Kill a(0) & "\Stationkeeper Data\styles_word.json"
    SKW_CapTestDir = a(0) & "\Stationkeeper Data"
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Delete
    d.Content.InsertAfter "Tabs" & vbTab & "two" & vbTab & "three" & vbCr & "Heavy" & vbTab & "one"
    Set st = d.Styles.Add("ZZ Tabs", 1)
    st.BaseStyle = d.Styles(-1).NameLocal
    st.ParagraphFormat.TabStops.ClearAll
    st.ParagraphFormat.TabStops.Add Position:=36, Alignment:=0, Leader:=0
    st.ParagraphFormat.TabStops.Add Position:=234, Alignment:=1, Leader:=0
    st.ParagraphFormat.TabStops.Add Position:=468, Alignment:=2, Leader:=1
    With st.ParagraphFormat.Borders(-1)
        .LineStyle = 1: .LineWidth = 8: .Color = RGB(31, 56, 100)
    End With
    With st.ParagraphFormat.Borders(-3)
        .LineStyle = 7: .LineWidth = 4: .Color = RGB(31, 56, 100)
    End With
    st.ParagraphFormat.Borders.DistanceFromBottom = 4
    st.ParagraphFormat.Shading.BackgroundPatternColor = RGB(217, 226, 243)
    st.Font.StrikeThrough = True
    st.Font.Spacing = 1
    st.Font.Kerning = 14
    st.NoProofing = True
    st.ParagraphFormat.OutlineLevel = 2
    st.ParagraphFormat.Hyphenation = False
    st.NoSpaceBetweenParagraphsOfSameStyle = True
    st.QuickStyle = True
    st.Priority = 7
    d.Paragraphs(1).Style = st
    Set st = d.Styles.Add("ZZ Heavy", 1)
    st.BaseStyle = d.Styles(-1).NameLocal
    st.ParagraphFormat.TabStops.Add Position:=72, Alignment:=2, Leader:=4
    d.Paragraphs(2).Style = st
    Set st = d.Styles.Add("ZZ Sup", 2)
    st.Font.Superscript = True
    st.Font.Spacing = 0.5
    stage = "check"
    s = s & " ## check: " & SKW_CaptureStylesCheck("ZZ Tabs|ZZ Heavy|ZZ Sup") & " ## " & ReportText()
    CloseReport
    d.Activate
    stage = "write"
    s = s & " ## write: " & SKW_CaptureStylesWrite("ZZ Tabs|ZZ Heavy|ZZ Sup")
    For Each nm In Array("ZZ Tabs", "ZZ Heavy", "ZZ Sup")
        Set r = CapEntry("styles_word.json", "name", CStr(nm))
        s = s & " ## " & nm & ":"
        For Each c In Array("Type", "Tab stops", "Border above", "Border below", "Border left", "Border right", "Shading (hex, or none)", "Strikethrough", _
                "Character spacing (pt)", "Kerning from (pt)", "Do not check spelling", "Superscript or subscript", "Outline level", "No hyphenation", _
                "No space between paragraphs of the same style", "Show in the Styles gallery", "Order in the gallery", "Theme font", "Linked style")
            v = CapVal(r, LCase$(CStr(c)))
            If v <> "(none)" And Len(v) > 0 Then
                s = s & " " & c & "=" & v & ";"
                cells = cells & nm & "|" & c & "|" & v & vbLf
            End If
        Next
    Next
    stage = "read back"
    Set r = CapEntry("styles_word.json", "name", "ZZ Tabs")
    s = s & " ## read: tabs=" & TabsOf(CapVal(r, "tab stops")) & " above=" & BorderOf(CapVal(r, "border above")) & " below=" & BorderOf(CapVal(r, "border below")) & _
        " heavy=" & TabsOf(CapVal(CapEntry("styles_word.json", "name", "ZZ Heavy"), "tab stops")) & " same=" & SKW_SameChoice("Styles", "Type", CapVal(r, "type"), "paragraph")
    s = s & " held=" & SKW_ChoiceHeld("Styles", "Type", "Paragraph") & "," & SKW_ChoiceHeld("Styles", "Type", "List") & "," & SKW_ChoiceHeld("Styles", "Outline level", "Level 2") & _
        "," & SKW_ChoiceHeld("Table types", "Caption position", "Above")
    stage = "files"
    PutUtf8 a(0) & "\forms-styles.xml", d.Range(0, 0).WordOpenXML
    PutUtf8 a(0) & "\forms-cells.txt", cells
    SKW_CapTestDir = ""
    SKW_SetStandardsPath prev
    SKW_SetEffortStdPath prevE
    d.Close SaveChanges:=0
    TW_CaptureForms = s
    Exit Function
Bad:
    TW_CaptureForms = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    SKW_CapTestDir = ""
    SKW_SetStandardsPath prev
    SKW_SetEffortStdPath prevE
    d.Close SaveChanges:=0
End Function

Private Sub PutUtf8(ByVal p As String, ByVal text As String)
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8"
    st.Open
    st.WriteText text
    st.SaveToFile p, 2
    st.Close
End Sub
' ---------------------------------------------------------------------
' 1.32.0: the Styles tab by Name and Set together (open item B25; his answer to U2, 2026-12-03). arg: the work folder.
' ---------------------------------------------------------------------
Private Function NsRow(ByVal nm As String, ByVal setName As String, ByVal stt As String, ByVal font As String) As Object
    Dim r As Object
    Set r = CreateObject("Scripting.Dictionary")
    r("Name") = nm: r("Status") = stt: r("Font") = font
    If Len(setName) > 0 Then r("Set") = setName
    Set NsRow = r
End Function

' The font of the row a style set uses, or (none).
Private Function NsFont(ByVal rows As Collection, ByVal nm As String, ByVal setName As String) As String
    Dim r As Object
    Set r = SKW_StyleRowFor(rows, nm, setName)
    If r Is Nothing Then NsFont = "(none)" Else NsFont = r("font")
End Function

' Every row of a name on the Styles tab, as set:status;set:status.
Private Function NsList(ByVal nm As String) As String
    Dim r As Object, s As String
    For Each r In SKW_WbRows("Styles")
        If StrComp(r("name"), nm, vbTextCompare) = 0 Then s = s & IIf(Len(s) > 0, ";", "") & r("set") & ":" & r("status")
    Next
    NsList = s
End Function

' 1.52.0: the styles captured for the effort, as name:set in the order captured.
Private Function CapList() As String
    Dim a As Variant, s As String
    For Each a In SKW_CapItems("styles_word.json")
        s = s & IIf(Len(s) > 0, ";", "") & a("name") & ":" & a("set")
    Next
    CapList = s
End Function

' Adds one row to a workbook's Styles tab by hand, as a person would in Excel.
Private Sub NsAppend(ByVal p As String, ByVal nm As String, ByVal setName As String)
    Dim xl As Object, wb As Object, ws As Object, c As Long, lastR As Long, nc As Long, sc As Long, stc As Long
    Set xl = CreateObject("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    Set wb = xl.Workbooks.Open(FileName:=p, UpdateLinks:=0, ReadOnly:=False, AddToMru:=False)
    Set ws = wb.Worksheets("Styles")
    For c = 1 To ws.UsedRange.Columns.Count
        Select Case LCase$(CStr(ws.Cells(1, c).Value))
            Case "name": nc = c
            Case "set": sc = c
            Case "status": stc = c
        End Select
    Next
    lastR = ws.Cells(ws.Rows.Count, nc).End(-4162).Row + 1
    ws.Cells(lastR, nc).Value = nm
    ws.Cells(lastR, sc).Value = setName
    ws.Cells(lastR, stc).Value = "Approved"
    wb.Save
    wb.Close False
    xl.Quit
End Sub

' 1.65.0: the box that says the folder is being looked through closes after the look, when no tool had one open.
Public Function TW_FindBox(ByVal folder As String) As String
    Dim d As Object, s As String, prevE As String
    SKW_Quiet = True
    On Error GoTo Bad
    prevE = SKW_EffortStdPath()
    SKW_SetEffortStdPath ""
    If Len(Dir$(folder, vbDirectory)) = 0 Then MkDir folder
    If Len(Dir$(folder & "\Kestrel box.xlsx")) > 0 Then Kill folder & "\Kestrel box.xlsx"
    s = "new: " & Left$(SKW_NewWorkbook(folder & "\Kestrel box.xlsx", "Effort Standards", "Kestrel"), 20)
    Set d = Documents.Add
    d.SaveAs2 FileName:=folder & "\Kestrel box.docx", FileFormat:=12, AddToRecentFiles:=False
    d.Activate
    SKW_ProgressDone
    SKW_ProgressLine = ""
    SKW_ProgressForce = True
    s = s & " ## found=" & (Len(SKW_FindEffortStd(False)) > 0)
    s = s & " ## box said=[" & SKW_ProgressLine & "] now=" & SKW_ProgressProbe()
Done:
    On Error Resume Next
    SKW_ProgressForce = False
    SKW_ProgressDone
    d.Close SaveChanges:=0
    SKW_SetEffortStdPath prevE
    SKW_ForgetEffort
    TW_FindBox = s
    Exit Function
Bad:
    s = s & " ## ERROR " & Err.Number & " " & Err.Description
    Resume Done
End Function

Public Function TW_NameSet(ByVal arg As String) As String
    Dim s As String, prev As String, prevE As String, stage As String, book As String, eb As String, rows As Collection, r As Object
    Dim nA As Long, nC As Long, nS As Long, d As Object, st As Object, v As Variant, i As Long, w As Collection
    SKW_Quiet = True
    On Error GoTo Bad
    stage = "setup"
    prev = SKW_StandardsPath(): prevE = SKW_EffortStdPath()
    SKW_SetEffortStdPath ""
    SKW_TestTemplate = ""
    book = arg & "\Name and Set.xlsx"
    eb = arg & "\Heron Effort Standards (sets).xlsx"
    If Len(Dir$(book)) > 0 Then Kill book
    If Len(Dir$(eb)) > 0 Then Kill eb
    s = "new: " & SKW_NewWorkbook(book, "Global Standards", "Heron")
    stage = "write"
    Set rows = New Collection
    rows.Add NsRow("ZZ Body", "", "Approved", "Arial")
    rows.Add NsRow("ZZ Body", "Page-limited RFP", "Approved", "Aptos")
    rows.Add NsRow("ZZ Only", "RFP", "Draft", "Calibri")
    s = s & " ## write: [" & SKW_BookWriteTo(book, "Styles", "Name", rows, False, nA, nC, nS) & "] added=" & nA & " same=" & nS
    s = s & " ## again: [" & SKW_BookWriteTo(book, "Styles", "Name", rows, False, nA, nC, nS) & "] added=" & nA & " same=" & nS
    Set rows = New Collection
    Set r = CreateObject("Scripting.Dictionary")
    r("Name") = "ZZ Heron Proposal": r("Status") = "Approved": r("Style set") = "Page-limited RFP"
    rows.Add r
    s = s & " ## template: [" & SKW_BookWriteTo(book, "Templates", "Name", rows, False, nA, nC, nS) & "] added=" & nA
    SKW_SetStandardsPath book
    stage = "read"
    SKW_ProgressDone
    SKW_ProgressLine = ""
    SKW_ProgressForce = True
    Set w = SKW_WbRows("Styles")
    SKW_ProgressForce = False
    s = s & " ## box said=[" & SKW_ProgressLine & "] now=" & SKW_ProgressProbe()
    SKW_ProgressDone
    s = s & " ## rows=" & w.Count & " std=" & NsFont(w, "ZZ Body", "") & " pl=" & NsFont(w, "ZZ Body", "Page-limited RFP") & " rfp=" & NsFont(w, "ZZ Body", "RFP") & _
        " case=" & NsFont(w, "zz body", "PAGE-LIMITED rfp") & " only=" & NsFont(w, "ZZ Only", "") & " onlypl=" & NsFont(w, "ZZ Only", "Page-limited RFP") & " onlyrfp=" & NsFont(w, "ZZ Only", "RFP")
    stage = "set in use"
    SKW_TestTemplate = "ZZ Heron Proposal.dotx"
    s = s & " ## inuse=[" & SKW_StyleSetInUse(Nothing) & "]"
    SKW_TestTemplate = "ZZ Other.dotx"
    s = s & " other=[" & SKW_StyleSetInUse(Nothing) & "] said=[" & SKW_ValOtherTemplate(Nothing) & "]"
    SKW_TestTemplate = "zz heron proposal.dotm"
    s = s & " own=[" & SKW_ValOtherTemplate(Nothing) & "]"
    SKW_TestTemplate = ""
    s = s & " none=[" & SKW_StyleSetInUse(Nothing) & "]"
    stage = "effort"
    s = s & " ## effnew: " & Left$(SKW_NewWorkbook(eb, "Effort Standards", "Heron"), 20)
    Set rows = New Collection
    rows.Add NsRow("ZZ Body", "Page-limited RFP", "Approved", "Georgia")
    s = s & " ## effwrite: [" & SKW_BookWriteTo(eb, "Styles", "Name", rows, False, nA, nC, nS) & "] added=" & nA
    SKW_SetEffortStdPath eb
    Set w = SKW_WbRows("Styles")
    nA = 0
    For Each r In w
        If StrComp(r("name"), "ZZ Body", vbTextCompare) = 0 Then nA = nA + 1
    Next
    s = s & " ## overlay: body rows=" & nA & " std=" & NsFont(w, "ZZ Body", "") & " pl=" & NsFont(w, "ZZ Body", "Page-limited RFP")
    SKW_SetEffortStdPath ""
    stage = "check fine"
    s = s & " ## fine: " & SKW_CheckWorkbook(book) & " ## " & ReportText()
    CloseReport
    stage = "check repeat"
    NsAppend book, "ZZ Body", "Page-limited RFP"
    s = s & " ## repeat: " & SKW_CheckWorkbook(book) & " ## " & ReportText()
    CloseReport
    SKW_SetStandardsPath book
    stage = "capture"
    ' 1.52.0 (MC1): captures go to the effort's styles_word.json; the workbook rows stay as they were.
    If Len(Dir$(arg & "\Stationkeeper Data", vbDirectory)) = 0 Then MkDir arg & "\Stationkeeper Data"
    SKW_CapTestDir = arg & "\Stationkeeper Data"
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Delete
    d.Content.InsertAfter "One" & vbCr & "Two" & vbCr & "Three" & vbCr & "Four"
    i = 0
    For Each v In Array("ZZ Body", "ZZ Only", "ZZ New", "ZZ Plain")
        i = i + 1
        Set st = d.Styles.Add(CStr(v), 1)
        st.BaseStyle = d.Styles(-1).NameLocal
        d.Paragraphs(i).Style = st
    Next
    SKW_TestTemplate = "ZZ Heron Proposal.dotx"
    s = s & " ## setcheck: " & SKW_CaptureStylesCheck("ZZ Body|ZZ Only|ZZ New") & " ## " & ReportText()
    CloseReport
    d.Activate
    s = s & " ## setwrite: " & SKW_CaptureStylesWrite("ZZ Body|ZZ Only|ZZ New")
    s = s & " ## after: only=[" & NsList("ZZ Only") & "] new=[" & NsList("ZZ New") & "] body=[" & NsList("ZZ Body") & "] captured=[" & CapList() & "]"
    d.Activate
    s = s & " ## setagain: " & SKW_CaptureStylesWrite("ZZ Body|ZZ Only|ZZ New")
    stage = "no set"
    SKW_TestTemplate = "ZZ Other.dotx"
    d.Activate
    s = s & " ## noset: " & SKW_CaptureStylesCheck("ZZ Body|ZZ Only|ZZ New|ZZ Plain") & " ## " & ReportText()
    CloseReport
    d.Activate
    s = s & " ## nosetwrite: " & SKW_CaptureStylesWrite("ZZ Body|ZZ Only|ZZ New|ZZ Plain") & " plain=[" & NsList("ZZ Plain") & "] captured=[" & CapList() & "]"
    d.Close False
    SKW_TestTemplate = ""
    SKW_CapTestDir = ""
    SKW_SetStandardsPath prev
    SKW_SetEffortStdPath prevE
    TW_NameSet = s
    Exit Function
Bad:
    TW_NameSet = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    SKW_TestTemplate = ""
    If Not d Is Nothing Then d.Close False
    SKW_SetStandardsPath prev
    SKW_SetEffortStdPath prevE
End Function

' ---------------------------------------------------------------------
' 1.33.0 (M-FU): Apply First-Use Fixes reads the app's first_use_fixes.json (Stationkeeper 4.155.0, firstusefix.py)
' and applies its edits as tracked changes. Fictional Kestrel text only.
' ---------------------------------------------------------------------
Private Function FuTestEdit(ByVal para As Long, ByVal ctx As String, ByVal fnd As String, ByVal rep As String) As String
    FuTestEdit = "{""para"": " & para & ", ""context"": """ & ctx & """, ""at"": " & (InStr(ctx, fnd) - 1) & _
        ", ""find"": """ & fnd & """, ""replace"": """ & rep & """}"
End Function

Private Function FuTestFix(ByVal term As String, ByVal dfn As String, ByVal kind As String, ByVal para As Long, ByVal edits As String) As String
    FuTestFix = "{""term"": """ & term & """, ""definition"": """ & dfn & """, ""kind"": """ & kind & """, ""para"": " & para & _
        ", ""where"": """", ""edits"": [" & edits & "]}"
End Function

Private Function FuTestDoc(ByVal path As String) As Object
    Dim d As Object
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Delete
    d.Content.InsertAfter "The KRI records each pass over the range." & vbCr & _
        "Each Kestrel Range Instrument (KRI) is checked before the survey." & vbCr & _
        "The Kestrel Range Instrument (KRI) is calibrated again at the end." & vbCr & _
        "The field data log (FDL) is kept for a year." & vbCr & _
        "The Survey Planning Board (SPB) meets weekly. The SPB reviews the Survey Planning Board (SPB) notes." & vbCr & _
        "The Osprey Link Module notes are filed."
    If Len(path) > 0 Then d.SaveAs2 FileName:=path, FileFormat:=wdFormatXMLDocument
    Set FuTestDoc = d
End Function

Private Function FuTestText(ByVal d As Object) As String
    Dim i As Long, s As String
    For i = 1 To d.Paragraphs.Count
        s = s & IIf(i > 1, " / ", "") & Replace(d.Paragraphs(i).Range.Text, vbCr, "")
    Next
    FuTestText = s
End Function

' 1.33.1 (WF2): words around a change found in thousands of places. Before, each place cost a count of the paragraphs
' before it and Word ran for half an hour; now it stops at FU_MAXHITS places and the edit is skipped and listed.
Public Function TW_FirstUseMany(ByVal arg As String) As String
    Dim s As String, fso As Object, eff As String, d As Object, i As Long, txt As String, t0 As Single, r As String, j As String
    SKW_Quiet = True
    On Error GoTo Bad
    Set fso = CreateObject("Scripting.FileSystemObject")
    eff = arg & "\Kestrel Many"
    If fso.FolderExists(eff) Then fso.DeleteFolder eff, True
    fso.CreateFolder eff: fso.CreateFolder eff & "\Drafts": fso.CreateFolder eff & "\Stationkeeper Data"
    j = "{""format"": 1, ""written"": ""2026-12-08 09:00"", ""volumes"": {""Volume 3"": {""draft"": ""Kestrel Volume 3.docx"", " & _
        """checked"": ""2026-12-08 09:00"", ""fixes"": [" & FuTestFix("KRI", "Kestrel Range Instrument", "before", 1, _
        FuTestEdit(1, "The KRI records each pass", "KRI", "Kestrel Range Instrument (KRI)") & ", " & _
        FuTestEdit(2, "Each Kestrel Range Instrument (KRI) is checked", "Kestrel Range Instrument (KRI)", "KRI")) & "]}}}"
    SKW_WriteUtf8 eff & "\Stationkeeper Data\first_use_fixes.json", j
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Delete
    txt = "The KRI records each pass over the range." & vbCr
    For i = 1 To 3000
        txt = txt & "Each Kestrel Range Instrument (KRI) is checked before the survey." & vbCr
    Next
    d.Content.InsertAfter txt
    d.SaveAs2 FileName:=eff & "\Drafts\Kestrel Volume 3.docx", FileFormat:=wdFormatXMLDocument
    t0 = Timer
    r = Replace(SKW_ApplyFirstUseFixes("all"), vbCr, " / ")
    s = "many: " & r & " ## quick=" & ((Timer - t0) < 60) & " ## " & ReportText()
    CloseReport
    d.Close False
    TW_FirstUseMany = s
    Exit Function
Bad:
    TW_FirstUseMany = s & " ## ERROR: " & Err.Number & " " & Err.Description
    On Error Resume Next
    If Not d Is Nothing Then d.Close False
End Function

Public Function TW_FirstUse(ByVal arg As String) As String
    Dim s As String, stage As String, fso As Object, eff As String, dataDir As String, docP As String, j As String, d As Object
    Dim prevLink As String, before As String, r As String
    SKW_Quiet = True
    On Error GoTo Bad
    stage = "setup"
    prevLink = SK_LinkFolder()
    Set fso = CreateObject("Scripting.FileSystemObject")
    eff = arg & "\Kestrel Effort"
    If fso.FolderExists(eff) Then fso.DeleteFolder eff, True
    fso.CreateFolder eff
    fso.CreateFolder eff & "\Drafts"
    fso.CreateFolder eff & "\Elsewhere"
    dataDir = eff & "\Stationkeeper Data"
    docP = eff & "\Drafts\Kestrel Volume 1.docx"
    ' No answers from the app yet: it says so, offers the quick check, changes nothing.
    SK_SetLinkFolder ""
    Set d = FuTestDoc(eff & "\Elsewhere\Kestrel notes.docx")
    before = FuTestText(d)
    r = SKW_ApplyFirstUseFixes("all")
    s = "none: " & Left$(r, 3) & " offers=" & (InStr(r, "Acronyms > First use") > 0) & " same=" & (FuTestText(d) = before) & " revs=" & d.Revisions.Count
    d.Close False
    fso.CreateFolder dataDir
    j = "{""format"": 1, ""written"": ""2026-12-07 12:00"", ""volumes"": {" & _
        """Volume 2"": {""draft"": ""Kestrel Volume 2.docx"", ""checked"": ""2026-12-07 11:00"", ""fixes"": []}, " & _
        """Volume 1"": {""draft"": ""Kestrel Volume 1.docx"", ""checked"": ""2026-12-07 12:00"", ""fixes"": [" & _
        FuTestFix("KRI", "Kestrel Range Instrument", "before", 1, _
            FuTestEdit(1, "The KRI records each pass", "KRI", "Kestrel Range Instrument (KRI)") & ", " & _
            FuTestEdit(2, "Each Kestrel Range Instrument (KRI) is checked", "Kestrel Range Instrument (KRI)", "KRI") & ", " & _
            FuTestEdit(3, "The Kestrel Range Instrument (KRI) is calibrated", "Kestrel Range Instrument (KRI)", "KRI")) & ", " & _
        FuTestFix("FDL", "field data log", "once", 4, FuTestEdit(4, "The field data log (FDL) is kept", "field data log (FDL)", "field data log")) & ", " & _
        FuTestFix("SPB", "Survey Planning Board", "again", 5, FuTestEdit(5, "The SPB reviews the Survey Planning Board (SPB) notes.", "Survey Planning Board (SPB)", "SPB")) & ", " & _
        FuTestFix("OLM", "Osprey Link Module", "again", 6, FuTestEdit(6, "The Osprey Link Module (OLM) notes are filed.", "Osprey Link Module (OLM)", "OLM")) & ", " & _
        FuTestFix("ZRT", "Zone Relay Tower", "before", 7, _
            FuTestEdit(7, "The ZRT sends", "ZRT", "Zone Relay Tower (ZRT)") & ", " & FuTestEdit(5, "The SPB reviews", "SPB", "ZRT")) & _
        "]}}}"
    SKW_WriteUtf8 dataDir & "\first_use_fixes.json", j
    stage = "found"
    Set d = FuTestDoc(docP)
    s = s & " ## file=[" & Mid$(SKW_FirstUseFile(d), Len(eff) + 2) & "]"
    stage = "all"
    before = FuTestText(d)
    r = Replace(SKW_ApplyFirstUseFixes("all"), vbCr, " / ")
    s = s & " ## all: " & r & " ## " & ReportText()
    CloseReport
    d.Activate
    s = s & " ## tracked=" & (d.Revisions.Count > 0) & " track=" & d.TrackRevisions
    stage = "again"
    r = Replace(SKW_ApplyFirstUseFixes("all"), vbCr, " / ")
    s = s & " ## again: " & r
    CloseReport
    d.Activate
    stage = "accept"
    d.Revisions.AcceptAll
    s = s & " ## text=[" & FuTestText(d) & "]"
    d.Close False
    stage = "step"
    Set d = FuTestDoc(docP)
    before = FuTestText(d)
    r = Replace(SKW_ApplyFirstUseFixes("step:1,2,3"), vbCr, " / ")
    s = s & " ## step: " & r
    CloseReport
    d.Activate
    d.Revisions.AcceptAll
    s = s & " ## steptext=[" & FuTestText(d) & "]"
    d.Close False
    stage = "undo"
    Set d = FuTestDoc(docP)
    before = FuTestText(d)
    r = SKW_ApplyFirstUseFixes("all")
    CloseReport
    d.Activate
    d.Undo 1
    s = s & " ## undo: same=" & (FuTestText(d) = before) & " revs=" & d.Revisions.Count
    d.Close False
    stage = "named"
    Set d = FuTestDoc(eff & "\Drafts\Kestrel Volume 1 rev B.docx")
    r = Replace(SKW_ApplyFirstUseFixes("all"), vbCr, " / ")
    s = s & " ## othername: " & Left$(r, 60)
    CloseReport
    d.Activate
    r = Replace(SKW_ApplyFirstUseFixes("all", "Volume 2"), vbCr, " / ")
    s = s & " ## vol2: " & Left$(r, 3) & " " & (InStr(r, "No finding of Volume 2 is answered Fix") > 0)
    d.Close False
    stage = "linked"
    SK_SetLinkFolder eff
    Set d = FuTestDoc("")
    s = s & " ## linked=[" & (SKW_FirstUseFile(d) = dataDir & "\first_use_fixes.json") & "]"
    d.Close False
    SK_SetLinkFolder prevLink
    TW_FirstUse = s
    Exit Function
Bad:
    TW_FirstUse = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    If Not d Is Nothing Then d.Close False
    SK_SetLinkFolder prevLink
End Function

' 1.36.0 (M-FU2; app 4.197.0, FU4): the First Use window and one set of answers with the app. The app's file is format 2
' (every finding with its key and answer); the window writes first_use_word.json beside it and never the app's file; the
' later answer wins. Fictional (Kestrel) words.
Private Function FuTestFind(ByVal k As String, ByVal term As String, ByVal dfn As String, ByVal kind As String, ByVal para As Long, _
                            ByVal edits As String, ByVal ans As String, ByVal at As String) As String
    FuTestFind = "{""key"": """ & k & """, ""term"": """ & term & """, ""definition"": """ & dfn & """, ""kind"": """ & kind & _
        """, ""para"": " & para & ", ""where"": ""words around " & term & """, ""edits"": [" & edits & "], ""answer"": """ & ans & _
        """, ""answered"": """ & at & """}"
End Function

Public Function TW_FirstUse136(ByVal arg As String) As String
    Dim s As String, stage As String, fso As Object, eff As String, dataDir As String, j As String, d As Object, appBefore As String
    Dim prevLink As String, w As String
    SKW_Quiet = True
    On Error GoTo Bad
    stage = "setup"
    prevLink = SK_LinkFolder()
    SK_SetLinkFolder ""
    Set fso = CreateObject("Scripting.FileSystemObject")
    eff = arg & "\Kestrel Form"
    If fso.FolderExists(eff) Then fso.DeleteFolder eff, True
    fso.CreateFolder eff: fso.CreateFolder eff & "\Drafts"
    dataDir = eff & "\Stationkeeper Data"
    fso.CreateFolder dataDir
    j = "{""format"": 2, ""written"": ""2026-12-15 10:00"", ""volumes"": {""Volume 1"": {""draft"": ""Kestrel Volume 1.docx"", " & _
        """checked"": ""2026-12-15 10:00"", ""findings"": [" & _
        FuTestFind("before|KRI|k1", "KRI", "Kestrel Range Instrument", "before", 1, _
            FuTestEdit(1, "The KRI records each pass", "KRI", "Kestrel Range Instrument (KRI)") & ", " & _
            FuTestEdit(2, "Each Kestrel Range Instrument (KRI) is checked", "Kestrel Range Instrument (KRI)", "KRI"), "fix", "2026-12-15 10:00:00") & ", " & _
        FuTestFind("once|FDL|f1", "FDL", "field data log", "once", 4, _
            FuTestEdit(4, "The field data log (FDL) is kept", "field data log (FDL)", "field data log"), "", "") & ", " & _
        FuTestFind("again|SPB|s1", "SPB", "Survey Planning Board", "again", 5, _
            FuTestEdit(5, "The SPB reviews the Survey Planning Board (SPB) notes.", "Survey Planning Board (SPB)", "SPB"), "leave", "2026-12-15 10:00:00") & _
        "]}}}"
    SKW_WriteUtf8 dataDir & "\first_use_fixes.json", j
    SKW_WriteUtf8 dataDir & "\first_use_word.json", "{""format"": 1, ""volumes"": {""Volume 1"": {""answers"": {""again|SPB|s1"": {""answer"": ""fix"", ""at"": ""2026-12-15 11:00:00""}}}}}"
    appBefore = SKW_ReadUtf8(dataDir & "\first_use_fixes.json")
    Set d = FuTestDoc(eff & "\Drafts\Kestrel Volume 1.docx")
    stage = "open"
    s = "open: [" & SKW_FuOpen("") & "] vol=" & SKW_FuVolume()
    Load frmSKWFirstUse
    s = s & " ## first: " & frmSKWFirstUse.TestState()
    stage = "next"
    s = s & " ## next: " & frmSKWFirstUse.TestPress("next")
    stage = "leave"
    s = s & " ## leave: " & frmSKWFirstUse.TestPress("leave")
    w = SKW_ReadUtf8(dataDir & "\first_use_word.json")
    s = s & " ## wordleave=" & (InStr(w, """once|FDL|f1"": {""answer"": ""leave""") > 0) & " textsame=" & (d.Revisions.Count = 0)
    stage = "fix"
    frmSKWFirstUse.TestPress "back"
    s = s & " ## back: " & frmSKWFirstUse.TestPress("back")
    s = s & " ## fix: " & frmSKWFirstUse.TestPress("fix") & " revs=" & (d.Revisions.Count > 0)
    stage = "all"
    s = s & " ## all: " & frmSKWFirstUse.TestPress("all")
    w = SKW_ReadUtf8(dataDir & "\first_use_word.json")
    s = s & " ## wordfixed=" & (InStr(w, """before|KRI|k1"": {""answer"": ""fixed""") > 0) & "," & (InStr(w, """again|SPB|s1"": {""answer"": ""fixed""") > 0)
    s = s & " ## appsame=" & (SKW_ReadUtf8(dataDir & "\first_use_fixes.json") = appBefore)
    s = s & " ## brand: " & frmSKWFirstUse.TestBrand()
    Unload frmSKWFirstUse
    stage = "accept"
    d.Revisions.AcceptAll
    s = s & " ## text=[" & FuTestText(d) & "]"
    d.Close False
    stage = "again"
    Set d = FuTestDoc(eff & "\Drafts\Kestrel Volume 1.docx")
    SKW_FuOpen ""
    s = s & " ## reopened: " & SKW_FuAnswerWords(1) & " / " & SKW_FuAnswerWords(2) & " / " & SKW_FuAnswerWords(3)
    d.Close False
    SK_SetLinkFolder prevLink
    TW_FirstUse136 = s
    Exit Function
Bad:
    TW_FirstUse136 = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    Unload frmSKWFirstUse
    If Not d Is Nothing Then d.Close False
    SK_SetLinkFolder prevLink
End Function

' 1.41.0 (M-UO, app 4.211.1 UO-B; his answers of 2026-12-16, UO1 "Kept, marked Written out", UO2 "Ask each place, no
' default"): a Used once finding's buttons are Write it out here and Keep the acronym; Write it out here makes the app's
' change; Keep the acronym on a bare one spells it out there ("Meaning (TERM)"); a picture's one says so and changes nothing.
' Fictional (Kestrel) words.
Public Function TW_UsedOnce141(ByVal arg As String) As String
    Dim s As String, stage As String, fso As Object, eff As String, dataDir As String, j As String, d As Object, w As String
    Dim prevLink As String, r As Object
    SKW_Quiet = True
    On Error GoTo Bad
    stage = "setup"
    prevLink = SK_LinkFolder(): SK_SetLinkFolder ""
    Set fso = CreateObject("Scripting.FileSystemObject")
    eff = arg & "\Kestrel Once"
    If fso.FolderExists(eff) Then fso.DeleteFolder eff, True
    fso.CreateFolder eff: fso.CreateFolder eff & "\Drafts"
    dataDir = eff & "\Stationkeeper Data"
    fso.CreateFolder dataDir
    j = "{""format"": 2, ""written"": ""2026-12-17 10:00"", ""volumes"": {""Volume 1"": {""draft"": ""Kestrel Volume 1.docx"", " & _
        """checked"": ""2026-12-17 10:00"", ""findings"": [" & _
        FuTestFind("once|FDL|f1", "FDL", "field data log", "once", 4, _
            FuTestEdit(4, "The field data log (FDL) is kept", "field data log (FDL)", "field data log"), "", "") & ", " & _
        FuTestFind("once|OLM|o1", "OLM", "Osprey Link Module", "once", 6, _
            FuTestEdit(6, "The OLM notes are filed.", "OLM", "Osprey Link Module"), "", "") & ", " & _
        FuTestFind("before|KRI|k1", "KRI", "Kestrel Range Instrument", "before", 1, _
            FuTestEdit(1, "The KRI records each pass", "KRI", "Kestrel Range Instrument (KRI)"), "", "") & ", " & _
        FuTestFind("once|ZRT|z1", "ZRT", "Zone Relay Tower", "once", 1, "", "", "") & _
        "]}}}"
    SKW_WriteUtf8 dataDir & "\first_use_fixes.json", j
    Set d = FuTestDoc(eff & "\Drafts\Kestrel Volume 1.docx")
    Set r = d.Paragraphs(6).Range: r.MoveEnd 1, -1: r.Text = "The OLM notes are filed."
    stage = "open"
    s = "open: [" & SKW_FuOpen("") & "] kinds=" & SKW_FuKindWords(1) & "/" & SKW_FuKindWords(3) & _
        " buttons=" & SKW_FuButtonWords(1) & "/" & SKW_FuButtonWords(3)
    Load frmSKWFirstUse
    s = s & " ## first: " & frmSKWFirstUse.TestState()
    stage = "write"
    s = s & " ## write: " & frmSKWFirstUse.TestPress("fix")
    stage = "keep"
    s = s & " ## keep: " & frmSKWFirstUse.TestPress("leave")
    stage = "picture"
    s = s & " ## shown: " & frmSKWFirstUse.TestPress("next")
    s = s & " ## picture: " & frmSKWFirstUse.TestPress("fix")
    Unload frmSKWFirstUse
    w = SKW_ReadUtf8(dataDir & "\first_use_word.json")
    s = s & " ## word=" & (InStr(w, """once|FDL|f1"": {""answer"": ""fixed""") > 0) & "," & (InStr(w, """once|OLM|o1"": {""answer"": ""leave""") > 0) & _
        "," & (InStr(w, """once|ZRT|z1""") = 0)
    s = s & " ## answers: " & SKW_FuAnswerWords(1) & " / " & SKW_FuAnswerWords(2) & " / " & SKW_FuAnswerWords(4)
    d.Revisions.AcceptAll
    s = s & " ## text=[" & FuTestText(d) & "]"
    d.Close False
    SK_SetLinkFolder prevLink
    TW_UsedOnce141 = s
    Exit Function
Bad:
    TW_UsedOnce141 = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    Unload frmSKWFirstUse
    If Not d Is Nothing Then d.Close False
    SK_SetLinkFolder prevLink
End Function

' 1.37.0 (M-XS, app 4.201.0 XS-B): Not a term here and Add to exclusion list on selected text. Not a term here goes
' to not_here_word.json in the effort's Stationkeeper Data (and to no workbook); Add to exclusion list writes the row
' straight into the effort's workbook (This effort) or Exclusion Lists.xlsx beside the Global Standards (Every effort);
' a workbook open elsewhere is left alone and says so. Fictional (Kestrel) words.
Public Function TW_Exclude137(ByVal arg As String) As String
    Dim s As String, stage As String, fso As Object, eff As String, dataDir As String, d As Object, xl As Object, wb As Object
    Dim prevLink As String, prevStd As String, std As String, sharedBook As String, book As String, j As String, f As Integer
    SKW_Quiet = True
    On Error GoTo Bad
    stage = "setup"
    prevLink = SK_LinkFolder(): SK_SetLinkFolder ""
    prevStd = SKW_StandardsPath()
    Set fso = CreateObject("Scripting.FileSystemObject")
    eff = arg & "\Kestrel Exclude"
    If fso.FolderExists(eff) Then fso.DeleteFolder eff, True
    fso.CreateFolder eff: fso.CreateFolder eff & "\Drafts"
    dataDir = eff & "\Stationkeeper Data"
    fso.CreateFolder dataDir
    book = eff & "\Kestrel Exclude_Effort_Record.xlsx"
    std = eff & "\Global Standards.xlsx"
    sharedBook = eff & "\Exclusion Lists.xlsx"
    Set xl = CreateObject("Excel.Application")
    xl.DisplayAlerts = False
    Set wb = xl.Workbooks.Add
    wb.Worksheets(1).Name = "Exclusion List"
    wb.Worksheets(1).Range("A1:F1").Value = Array("Term", "List", "Other forms", "Meaning", "Note", "Added")
    wb.SaveAs book, 51: wb.Close False
    Set wb = xl.Workbooks.Add
    wb.Worksheets(1).Name = "Acronyms, Abbreviations, Units"
    wb.Worksheets(1).Range("A1:F1").Value = Array("Term", "Other forms", "Meaning", "Note", "Added from", "Added")
    wb.SaveAs sharedBook, 51: wb.Close False
    ' 1.46.0 (open item 197): ordinary words go to their own workbook, as Stationkeeper 4.233.0 keeps them.
    Set wb = xl.Workbooks.Add
    wb.Worksheets(1).Name = "Ordinary Words"
    wb.Worksheets(1).Range("A1:F1").Value = Array("Term", "Other forms", "Meaning", "Note", "Added from", "Added")
    wb.SaveAs eff & "\Ordinary Words.xlsx", 51: wb.Close False
    xl.Workbooks.Add.SaveAs std, 51: xl.Workbooks(1).Close False
    xl.Quit: Set xl = Nothing
    SKW_SetStandardsPath std
    Set d = FuTestDoc(eff & "\Drafts\Kestrel Volume 1.docx")
    stage = "nosel"
    d.Range(0, 0).Select
    s = "nosel=[" & SKW_XsSelected() & "] tab=" & SKW_XsTab("KRI") & "/" & SKW_XsTab("survey") & "/" & SKW_XsTab("range instrument")
    stage = "place"
    d.Paragraphs(1).Range.Words(2).Select
    s = s & " ## sel=[" & SKW_XsSelected() & "] ## place: " & SKW_XsNotHere(SKW_XsSelected(), "place")
    d.Paragraphs(4).Range.Words(6).Select
    s = s & " ## effort: " & SKW_XsNotHere(SKW_XsSelected(), "effort")
    j = SKW_ReadUtf8(dataDir & "\not_here_word.json")
    s = s & " ## json: two=" & (InStr(j, """term"": ""KRI"", ""where"": ""place"", ""sentence"": ""The KRI records each pass over the range.""") > 0) & _
        "," & (InStr(j, """term"": ""FDL"", ""where"": ""effort""") > 0) & " doc=" & (InStr(j, """document"": ""Kestrel Volume 1.docx""") > 0) & _
        " format=" & (Left$(j, 12) = "{""format"": 1")
    stage = "effort"
    s = s & " ## book: " & SKW_XsExclude("KRI", "effort")
    s = s & " ## again: " & SKW_XsExclude("KRI", "effort")
    ' 1.52.0 (MC1): this effort only; an older ribbon's "every" is this effort too, and nothing Global is written.
    s = s & " ## every: " & SKW_XsExclude("survey", "every")
    s = s & " ## every2: " & SKW_XsExclude("KRI", "every")
    stage = "read"
    Set xl = CreateObject("Excel.Application")
    Set wb = xl.Workbooks.Open(book, 0, True)
    s = s & " ## bookrow=" & wb.Worksheets("Exclusion List").Range("A2").Value & "|" & wb.Worksheets("Exclusion List").Range("B2").Value & "|" & (Len(wb.Worksheets("Exclusion List").Range("F2").Value) = 10) & "|" & wb.Worksheets("Exclusion List").Range("E2").Value & _
        " ## row3=" & wb.Worksheets("Exclusion List").Range("A3").Value & "|" & wb.Worksheets("Exclusion List").Range("B3").Value & " row4=[" & wb.Worksheets("Exclusion List").Range("A4").Value & "]"
    wb.Close False
    Set wb = xl.Workbooks.Open(sharedBook, 0, True)
    s = s & " ## sharedrows=" & wb.Worksheets("Acronyms, Abbreviations, Units").Range("A2").Value & " tabs=" & wb.Worksheets.Count
    wb.Close False
    Set wb = xl.Workbooks.Open(eff & "\Ordinary Words.xlsx", 0, True)
    s = s & " ## ordinary=" & wb.Worksheets("Ordinary Words").Range("A2").Value & "|" & wb.Worksheets("Ordinary Words").Range("E2").Value
    wb.Close False
    stage = "held"
    f = FreeFile
    Open sharedBook For Binary Access Read Write Lock Read Write As #f
    ' 1.46.0 (item 197): an ordinary word (CONTRACT) now goes to Ordinary Words.xlsx, so the held Exclusion Lists takes an acronym-shaped word
    s = s & " ## sharedheld: " & SKW_XsExclude("ZQV", "every")
    Close #f
    f = FreeFile
    Open book For Binary Access Read Write Lock Read Write As #f
    s = s & " ## held: " & SKW_XsExclude("ZQV", "effort")
    Close #f
    xl.Quit: Set xl = Nothing
    stage = "nobook"
    Kill book
    s = s & " ## nobook: " & SKW_XsExclude("KRI", "effort")
    d.Close False
    SK_SetLinkFolder prevLink
    SKW_SetStandardsPath prevStd
    TW_Exclude137 = s
    Exit Function
Bad:
    TW_Exclude137 = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    If f > 0 Then Close #f
    If Not xl Is Nothing Then xl.Quit
    If Not d Is Nothing Then d.Close False
    SK_SetLinkFolder prevLink
    SKW_SetStandardsPath prevStd
End Function

' 1.35.0 (app 4.194.0, FU2): Acronym Quick Check counts first use as the app does: from the first Heading 1 (the
' cover never counts; a Heading 1 over the table of contents is passed over), and never in the table of contents, a
' caption (by its style or a SEQ field), a title or a heading. Fictional (Kestrel) words.
Public Function TW_FirstUse135() As String
    Dim d As Object, s As String, r As Object, stage As String
    SKW_Quiet = True
    On Error GoTo Bad
    stage = "setup"
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Delete
    d.ActiveWindow.View.ShowFieldCodes = False
    d.Content.InsertAfter "Kestrel Ground Station (KGS) proposal for the Kestrel Program Office (KPO)" & vbCr & _
        "Contents" & vbCr & "TOCHERE" & vbCr & "Introduction" & vbCr & _
        "Kestrel Program Office (KPO) review layout" & vbCr & _
        "The KPO leads each review. The KGS links each site." & vbCr & _
        "The Quick Response Vehicle (QRV) carries spares. The QRV is fast."
    d.Paragraphs(1).Style = d.Styles(wdStyleTitle)
    d.Paragraphs(2).Style = d.Styles(wdStyleHeading1)
    d.Paragraphs(4).Style = d.Styles(wdStyleHeading1)
    Set r = d.Paragraphs(5).Range
    r.Collapse wdCollapseStart
    r.InsertAfter "Figure "
    r.Collapse wdCollapseEnd
    d.Fields.Add r, wdFieldEmpty, "SEQ Figure \* ARABIC", False
    Set r = d.Paragraphs(3).Range
    r.MoveEnd wdCharacter, -1
    r.Text = ""
    d.TablesOfContents.Add Range:=r, UseHeadingStyles:=True
    d.Fields.Update
    stage = "check"
    s = SKW_AcronymQuickCheck() & " ## " & ReportText()
    CloseReport
    d.Close SaveChanges:=0
    TW_FirstUse135 = s
    Exit Function
Bad:
    TW_FirstUse135 = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    CloseReport
    d.Close SaveChanges:=0
End Function

' ---------------------------------------------------------------------
' 1.38.0 (M-CF, with Stationkeeper 4.204.0 CF-A and 4.206.0 FL-A): a term cell read as the app reads it, and
' Acronym Quick Check leaves out the document's own list tables. Fictional Kestrel terms.
' ---------------------------------------------------------------------
Private Function Head138(ByVal row As String) As String
    Dim c As New Collection, x As Variant
    For Each x In Split(row, "|")
        c.Add CStr(x)
    Next
    Head138 = IIf(SKW_IsListHead(c), "Y", "N")
End Function

Public Function TW_TermForms138() As String
    Dim s As String, c As Variant, f As Variant, one As String, m As Object
    For Each c In Array("DEV (Dev)", "DEV/Dev", "PoP / POP", "DEV, Dev", "DEV; Dev", "DEV or Dev", "DEV" & vbLf & "Dev", _
                        "TT&C/TTC", "Inc/Inc.", "A/C", "C2/C4", "CDRL/CDRLs", "S/S", "Statement of Work (SOW)", "C(3)", _
                        "Telemetry, Tracking, and Command")
        one = ""
        For Each f In SKW_TermForms(CStr(c))
            one = one & IIf(Len(one) > 0, "+", "") & f
        Next
        s = s & "[" & Replace(CStr(c), vbLf, "\n") & "=" & one & "]"
    Next
    Set m = CreateObject("Scripting.Dictionary")
    SKW_AddTermForms m, "DEV/Dev", "Development"
    SKW_AddTermForms m, "Dev", "Other"
    s = s & " ## dict: DEV=" & m("DEV") & " Dev=" & m("Dev") & " n=" & m.Count
    s = s & " ## heads=" & Head138("Acronym|Definition") & Head138("No.|Acronym|Meaning") & Head138("Units of Measure|Meaning") & _
        Head138("List of Symbols") & Head138("Units & Symbols|Meaning") & Head138("Item|Unit Price|Quantity") & _
        Head138("Business Unit|Lead") & Head138("Terms|Definition") & _
        Head138("Item|Unit|Qty") & Head138("Parameter|Measurement|Threshold") & Head138("No.|Symbol|Description")
    TW_TermForms138 = s
End Function

Private Sub Table138(ByVal d As Object, ParamArray cells() As Variant)
    Dim r As Object, t As Object, i As Long
    Set r = AddPara(d, "")
    Set t = d.Tables.Add(r, (UBound(cells) + 1) \ 2, 2)
    For i = 0 To UBound(cells)
        t.Cell(i \ 2 + 1, i Mod 2 + 1).Range.Text = cells(i)
    Next
End Sub

' 1.39.0 (app 4.210.0): Quick Check finds mixed-case terms: ConMon in brackets and bare, DevSecOps, DoD, PoP; not PowerPoint,
' JavaScript, McKay, DeVos or the slip ThE. Fictional Kestrel text.
Public Function TW_Mixed139() As String
    Dim d As Object, s As String, stage As String
    SKW_Quiet = True
    On Error GoTo Bad
    stage = "setup"
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Delete
    AddPara d, "Introduction", "Heading 1"
    AddPara d, "Kestrel Continuous Monitoring (ConMon) covers the site. ConMon reports go to the DevSecOps desk."
    AddPara d, "The DoD sets the PoP. Slides are in PowerPoint and the viewer is in JavaScript."
    AddPara d, "Mr. McKay and Ms. DeVos review it. ThE draft is typed fast."
    AddPara d, "The No-Op case is logged on the Wi-Fi desk. We will Re-Do it with Co-Op staff."
    stage = "check"
    s = "words: " & MixedTerm("ConMon") & MixedTerm("DevSecOps") & MixedTerm("PoP") & MixedTerm("SoW") & MixedTerm("FedRAMP") & _
        MixedTerm("PowerPoint") & MixedTerm("McKay") & MixedTerm("ThE") & MixedTerm("DOD") & " hy: " & HyphenTerm("No-Op") & HyphenTerm("Wi-Fi") & HyphenTerm("Re-Do") & HyphenTerm("Co-Op") & HyphenTerm("Pre-Bid")
    s = s & " ## " & SKW_AcronymQuickCheck() & " ## " & ReportText()
    CloseReport
    d.Close SaveChanges:=0
    TW_Mixed139 = s
    Exit Function
Bad:
    TW_Mixed139 = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    CloseReport
    d.Close SaveChanges:=0
End Function

' 1.44.0 (M-FT, app 4.232.0 FT-A, open item 198; his answers FT1 and FT3 of 2026-12-18): a finding below the first-use
' number is Write it out here or Keep the acronym, and Keep changes nothing; Spelled out differently is Fix or Leave as
' it is, and Fix puts the list's words in place of the draft's. Acronym Quick Check counts the uses in the running text
' and holds a term to first use only at the number (the setting FirstUseNumber, 3). Fictional (Kestrel) words.
Public Function TW_FirstTight144(ByVal arg As String) As String
    Dim s As String, stage As String, fso As Object, eff As String, dataDir As String, j As String, d As Object
    Dim prevLink As String
    SKW_Quiet = True
    On Error GoTo Bad
    stage = "setup"
    prevLink = SK_LinkFolder(): SK_SetLinkFolder ""
    Set fso = CreateObject("Scripting.FileSystemObject")
    eff = arg & "\Kestrel Tight"
    If fso.FolderExists(eff) Then fso.DeleteFolder eff, True
    fso.CreateFolder eff: fso.CreateFolder eff & "\Drafts"
    dataDir = eff & "\Stationkeeper Data"
    fso.CreateFolder dataDir
    j = "{""format"": 2, ""written"": ""2026-12-19 10:00"", ""volumes"": {""Volume 1"": {""draft"": ""Kestrel Volume 1.docx"", " & _
        """checked"": ""2026-12-19 10:00"", ""findings"": [" & _
        FuTestFind("few|FDL|f1", "FDL", "field data log", "few", 4, _
            FuTestEdit(4, "The field data log (FDL) is kept", "field data log (FDL)", "field data log"), "", "") & ", " & _
        FuTestFind("differs|SPB|s1", "SPB", "Survey Planning Group", "differs", 5, _
            FuTestEdit(5, "The Survey Planning Board (SPB) meets weekly.", "Survey Planning Board", "Survey Planning Group"), "", "") & _
        "]}}}"
    SKW_WriteUtf8 dataDir & "\first_use_fixes.json", j
    Set d = FuTestDoc(eff & "\Drafts\Kestrel Volume 1.docx")
    stage = "open"
    s = "open: [" & SKW_FuOpen("") & "] kinds=" & SKW_FuKindWords(1) & "/" & SKW_FuKindWords(2) & _
        " buttons=" & SKW_FuButtonWords(1) & "/" & SKW_FuButtonWords(2)
    Load frmSKWFirstUse
    stage = "keep"
    s = s & " ## keep: " & frmSKWFirstUse.TestPress("leave") & " revs=" & d.Revisions.Count
    stage = "differs"
    s = s & " ## fix: " & frmSKWFirstUse.TestPress("fix")
    Unload frmSKWFirstUse
    d.Revisions.AcceptAll
    s = s & " ## text=[" & FuTestText(d) & "]"
    d.Close False
    stage = "quick"
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Delete
    AddPara d, "Approach", "Heading 1"
    AddPara d, "The KZQV is ready. The KZQV is done."
    AddPara d, "The KXRT is ready. The KXRT is done. The KXRT is filed."
    s = s & " ## quick: " & SKW_AcronymQuickCheck() & " ## " & ReportText()
    CloseReport
    d.Close SaveChanges:=0
    SK_SetLinkFolder prevLink
    TW_FirstTight144 = s
    Exit Function
Bad:
    TW_FirstTight144 = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    Unload frmSKWFirstUse
    CloseReport
    If Not d Is Nothing Then d.Close False
    SK_SetLinkFolder prevLink
End Function

' 1.40.0 (app 4.211.0, the first-use golden test): Quick Check reads a plural as a use (RFPs is RFP), keeps the earliest
' first use although plurals are found in a later pass, takes "(SOWs)" as spelled out, and Find takes Word's own line
' break, non-breaking hyphen and tab in the app's edits. Fictional Kestrel text.
Public Function TW_Plural140() As String
    Dim d As Object, s As String, stage As String
    SKW_Quiet = True
    On Error GoTo Bad
    stage = "setup"
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Delete
    AddPara d, "Introduction", "Heading 1"
    AddPara d, "We read the KRFPs closely."
    AddPara d, "The Kestrel Request for Proposal (KRFP) asks for a plan. Each KRFP is long."
    AddPara d, "The Kestrel Statements of Work (KSOWs) name each task. Each KSOW is priced."
    stage = "check"
    s = "find: " & SKW_FuFindText("a" & Chr$(11) & "b" & Chr$(30) & "c" & vbTab & "d^e")
    s = s & " ## " & SKW_AcronymQuickCheck() & " ## " & ReportText()
    CloseReport
    d.Close SaveChanges:=0
    TW_Plural140 = s
    Exit Function
Bad:
    TW_Plural140 = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    CloseReport
    d.Close SaveChanges:=0
End Function

Public Function TW_FrontLists138() As String
    Dim d As Object, s As String, stage As String
    SKW_Quiet = True
    On Error GoTo Bad
    stage = "setup"
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Delete
    AddPara d, "Acronyms and Abbreviations", "Heading 1"
    Table138 d, "Acronym", "Definition", "KTRS", "Kestrel Tracking Relay Station", "QZVF", "Quartz Verification Facility"
    AddPara d, "Units of Measure", "Heading 1"
    Table138 d, "Unit", "Meaning", "XRBU", "Xeric Radiance Base Unit"
    AddPara d, "Interfaces", "Heading 1"
    Table138 d, "Item", "Unit Price", "PLVX", "100"
    AddPara d, "Introduction", "Heading 1"
    AddPara d, "The Kestrel Tracking Relay Station (KTRS) meets the plan. The KTRS crew logs the MNWQ data."
    stage = "check"
    s = SKW_AcronymQuickCheck() & " ## " & ReportText()
    CloseReport
    d.Close SaveChanges:=0
    TW_FrontLists138 = s
    Exit Function
Bad:
    TW_FrontLists138 = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    CloseReport
    d.Close SaveChanges:=0
End Function

' ---------------------------------------------------------------------
' 1.42.0 (M-HS, open item 190; his seven answers of 2026-12-18): Remove Shapes from Headers and Footers, and
' D36 (each header's own count of floating objects). A fictional Kestrel document of three sections:
'   section 1 header: a picture "Kestrel logo", a text box "Draft for review", a text box holding a PAGE field,
'                     a Word text watermark (PowerPlusWaterMarkObject1, "DRAFT"), a line
'   section 1 footer: a picture and a horizontal line, in line with text
'   section 2 header: its own, a rectangle "Band"; its first-page header (first page off) a picture "Hidden logo"
'   section 3: every header and footer linked to section 2's
' ---------------------------------------------------------------------
Private Function HsTestDoc() As Object
    Dim d As Object, r As Object, i As Long, hf As Object, sh As Object
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Delete
    d.Content.InsertAfter "The Kestrel survey plan." & vbCr & "The range schedule." & vbCr & "The field data log."
    For i = 3 To 2 Step -1
        Set r = d.Paragraphs(i).Range
        r.Collapse wdCollapseStart
        r.InsertBreak wdSectionBreakNextPage
    Next
    Set hf = d.Sections(1).Headers(wdHeaderFooterPrimary)
    hf.Range.Text = "Kestrel Survey Plan"
    Set sh = hf.Shapes.AddPicture(TinyBmp(), False, True, 400, 20, 40, 40, hf.Range)
    sh.Name = "Kestrel logo"
    Set sh = hf.Shapes.AddTextbox(msoTextOrientationHorizontal, 300, 20, 90, 24, hf.Range)
    sh.Name = "Draft box"
    sh.TextFrame.TextRange.Text = "Draft for review"
    Set sh = hf.Shapes.AddTextbox(msoTextOrientationHorizontal, 500, 20, 60, 24, hf.Range)
    sh.Name = "Page box"
    sh.TextFrame.TextRange.Text = "Page "
    Set r = sh.TextFrame.TextRange
    r.MoveEnd wdCharacter, -1
    r.Collapse 0
    r.Fields.Add r, wdFieldPage
    Set sh = hf.Shapes.AddTextEffect(msoTextEffect1, "DRAFT", "Calibri", 40, False, False, 100, 300, hf.Range)
    sh.Name = "PowerPlusWaterMarkObject1"
    Set sh = hf.Shapes.AddLine(72, 60, 540, 60, hf.Range)
    sh.Name = "Rule"
    Set hf = d.Sections(1).Footers(wdHeaderFooterPrimary)
    hf.Range.Text = "Fictional footer"
    Set r = hf.Range
    r.MoveEnd wdCharacter, -1
    r.Collapse 0
    d.InlineShapes.AddPicture TinyBmp(), False, True, r
    Set r = hf.Range
    r.Collapse wdCollapseStart
    hf.Range.InlineShapes.AddHorizontalLineStandard r
    Set hf = d.Sections(2).Headers(wdHeaderFooterPrimary)
    hf.LinkToPrevious = False
    hf.Range.Text = ""
    Set sh = hf.Shapes.AddShape(msoShapeRectangle, 72, 20, 200, 20, hf.Range)
    sh.Name = "Band"
    Set hf = d.Sections(2).Headers(wdHeaderFooterFirstPage)
    hf.LinkToPrevious = False
    Set sh = hf.Shapes.AddPicture(TinyBmp(), False, True, 72, 20, 30, 30, hf.Range)
    sh.Name = "Hidden logo"
    d.Sections(2).PageSetup.DifferentFirstPageHeaderFooter = False
    Set HsTestDoc = d
End Function

Private Function HsCounts(ByVal d As Object) As String
    HsCounts = SKW_HfFloatCount(d.Sections(1).Headers(wdHeaderFooterPrimary)) & "/" & SKW_HfFloatCount(d.Sections(1).Footers(wdHeaderFooterPrimary)) & "/" & _
        SKW_HfFloatCount(d.Sections(2).Headers(wdHeaderFooterPrimary)) & "/" & SKW_HfFloatCount(d.Sections(2).Headers(wdHeaderFooterFirstPage)) & "/" & _
        SKW_HfFloatCount(d.Sections(3).Headers(wdHeaderFooterPrimary)) & " inline=" & d.Sections(1).Footers(wdHeaderFooterPrimary).Range.InlineShapes.Count & _
        " all=" & d.Sections(1).Headers(wdHeaderFooterPrimary).Shapes.Count & " link3=" & d.Sections(3).Headers(wdHeaderFooterPrimary).LinkToPrevious
End Function

' Each section's main header: the names of its own floating shapes, to see which ones a step took (the PC's first run).
Private Function HsNames(ByVal d As Object) As String
    Dim i As Long, sh As Object, t As String
    For i = 1 To d.Sections.Count
        t = t & " [" & i & ":"
        For Each sh In SKW_HfFloats(d.Sections(i).Headers(wdHeaderFooterPrimary))
            t = t & sh.Name & ","
        Next
        t = t & "]"
    Next
    HsNames = Mid$(t, 2)
End Function

Public Function TW_HeaderShapes142() As String
    Dim d As Object, s As String, stage As String, i As Long
    SKW_Quiet = True
    On Error GoTo Bad
    stage = "setup"
    Set d = HsTestDoc()
    d.Range(0, 0).Select
    stage = "counts"
    s = "counts=" & HsCounts(d)
    stage = "map"
    s = s & " ## map: " & SKW_HeaderMap() & " ## " & ReportText()
    CloseReport
    d.Activate
    d.Range(0, 0).Select
    stage = "scan"
    s = s & " ## scan: " & SKW_HsScan("doc")             ' its own statement: VBA read SKW_HsGroups before the scan ran
    s = s & " groups=" & Replace(SKW_HsGroups(), vbLf, " ; ")
    Load frmSKWHFShapes
    s = s & " ## first: " & frmSKWHFShapes.TestState()
    stage = "group"
    s = s & " ## pictures: " & frmSKWHFShapes.TestPress("group:1")
    s = s & " ## row0: " & frmSKWHFShapes.TestPress("row:0")
    stage = "show"
    s = s & " ## showhidden: " & frmSKWHFShapes.TestPress("show:2")
    s = s & " ## show: " & frmSKWHFShapes.TestPress("show:1") & " sel=" & Selection.StoryType
    stage = "all"
    s = s & " ## all: " & frmSKWHFShapes.TestPress("all")
    s = s & " ## allagain: " & frmSKWHFShapes.TestPress("all")
    stage = "pick"
    frmSKWHFShapes.TestPress "group:2"                     ' Watermarks
    frmSKWHFShapes.TestPress "group:3"                     ' Text boxes
    frmSKWHFShapes.TestPress "open:1"                      ' Pictures
    frmSKWHFShapes.TestPress "row:1"                       ' the footer's picture
    frmSKWHFShapes.TestPress "row:2"                       ' the hidden one
    s = s & " ## picked: " & frmSKWHFShapes.TestState()
    stage = "remove"
    s = s & " ## remove: " & frmSKWHFShapes.TestPress("remove")
    s = s & " ## after=" & HsCounts(d)
    stage = "undo"
    d.Undo 1
    s = s & " ## undone=" & HsCounts(d)
    Unload frmSKWHFShapes
    stage = "section"
    d.Activate
    d.Sections(3).Range.Paragraphs(1).Range.Select
    Selection.Collapse
    s = s & " ## sec: " & SKW_HsScan("section")
    s = s & " groups=" & Replace(SKW_HsGroups(), vbLf, " ; ") & " notes=" & Replace(SKW_HsNotes(), vbCr, " / ")
    Load frmSKWHFShapes
    s = s & " ## secform: " & frmSKWHFShapes.TestState()
    SKW_HsTick "3|h|1|F|1", True
    s = s & " ## secbefore=" & HsNames(d)
    s = s & " ## secremove: " & SKW_HsRemove() & " ## secafter=" & HsCounts(d) & " names=" & HsNames(d)
    stage = "brand"
    s = s & " ## brand: " & frmSKWHFShapes.TestBrand()
    Unload frmSKWHFShapes
    stage = "empty"
    d.Undo 1
    d.Sections(1).Range.Paragraphs(1).Range.Select
    Selection.Collapse
    For i = d.Sections(1).Headers(wdHeaderFooterPrimary).Shapes.Count To 1 Step -1
        d.Sections(1).Headers(wdHeaderFooterPrimary).Shapes(i).Delete
    Next
    For i = d.Sections(1).Footers(wdHeaderFooterPrimary).Range.InlineShapes.Count To 1 Step -1
        d.Sections(1).Footers(wdHeaderFooterPrimary).Range.InlineShapes(i).Delete
    Next
    s = s & " ## empty: " & SKW_HsScan("doc")
    Load frmSKWHFShapes
    s = s & " ## emptyform: " & frmSKWHFShapes.TestState()
    Unload frmSKWHFShapes
    d.Close SaveChanges:=0
    TW_HeaderShapes142 = s
    Exit Function
Bad:
    TW_HeaderShapes142 = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    Unload frmSKWHFShapes
    d.Close SaveChanges:=0
End Function

' ---------------------------------------------------------------------
' 1.43.0 (TE1, TE2, TE4 of claude/stationkeeper-technical-editing-direction.md). Run with Effort B linked at revision 7,
' published with the Style Sheet's lists ("te"). Fictional Kestrel text only.
' ---------------------------------------------------------------------
Private Function TeCount(ByVal d As Object, ByVal ch As String) As Long
    TeCount = Len(d.Content.Text) - Len(Replace(d.Content.Text, ch, ""))
End Function

Private Function TeCaps(ByVal d As Object) As String
    Dim x As Object, s As String
    For Each x In SKW_TeCapitals(d)
        s = s & IIf(Len(s) > 0, ",", "") & x("word")
    Next
    TeCaps = s
End Function

' ---------------------------------------------------------------------
' 1.45.0 (RU4 of claude/stationkeeper-rules-direction.md). Run with Effort B linked at revision 8, published with the
' Rules list ("ru"): the Rules page's on/off wins over the style sheet's; Rules in Use reports them. Fictional only.
' ---------------------------------------------------------------------
' 1.51.0 (RF1 of claude/stationkeeper-rules-direction.md): Effort B at revision 11 with the "rf" Rules rows (a break dash
' set for the effort, a fixed rule set aside as the customer asks). Every run names them first; Rules in Use lists them
' first. Fictional (Kestrel).
Public Function TW_RulesSet151() As String
    Dim d As Object, s As String, stage As String
    SKW_Quiet = True
    SKW_ForgetEffort
    SKW_TeForget
    On Error GoTo Bad
    stage = "note"
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.Content.Text = "A fictional Kestrel page -- with a break."
    s = "note=" & SKW_EffortSetRules()
    s = s & " ## say=" & Replace(SKW_WithSetNote("Done."), vbCr, " / ")
    s = s & " ## value=" & SKW_TeRuleValue("dash_break", "?")
    stage = "report"
    s = s & " ## said=" & SKW_RulesInUse()
    s = s & " ## report=" & Left$(ReportText(), 1200)
    CloseReport
    d.Close SaveChanges:=0
    SKW_TeForget
    TW_RulesSet151 = s
    Exit Function
Bad:
    TW_RulesSet151 = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    d.Close SaveChanges:=0
End Function

Public Function TW_RulesSetNone151() As String
    ' With no effort linked, nothing is named.
    SKW_ForgetEffort
    TW_RulesSetNone151 = "note=[" & SKW_EffortSetRules() & "] say=" & SKW_WithSetNote("Done.")
End Function

Public Function TW_Rules145() As String
    Dim d As Object, s As String, stage As String
    SKW_Quiet = True
    SKW_ForgetEffort
    SKW_TeForget
    On Error GoTo Bad
    stage = "rules"
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.Content.Text = "A fictional Kestrel page with the Program named."
    s = "on=" & SKW_TeRuleOn("capitals") & "/" & SKW_TeRuleOn("percent") & "/" & SKW_TeRuleOn("serial_comma")
    s = s & " ## fix: " & SKW_FixCapitals(False)
    stage = "report"
    ' Two statements: VBA can evaluate ReportText() before SKW_RulesInUse() in one & expression.
    s = s & " ## said=" & SKW_RulesInUse()
    s = s & " ## report=" & Left$(ReportText(), 900)
    CloseReport
    d.Close SaveChanges:=0
    SKW_TeForget
    TW_Rules145 = s
    Exit Function
Bad:
    TW_Rules145 = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    d.Close SaveChanges:=0
End Function

Public Function TW_TechEdit143() As String
    Dim d As Object, s As String, stage As String, r As Object, dd As String, t As Object, i As Long, txt As String
    SKW_Quiet = True
    SKW_ForgetEffort
    SKW_TeForget
    On Error GoTo Bad
    stage = "lists"
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.Content.Text = "A fictional Kestrel page."
    s = "lists=" & SKW_TechnicalEditLists()
    s = s & " ## report=" & Left$(ReportText(), 900)
    CloseReport
    s = s & " ## rules=" & SKW_TeRuleOn("capitals") & "/" & SKW_TeRuleOn("percent")
    d.Close SaveChanges:=0
    ' Keep Together
    stage = "keep"
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Text = "The Kestrel Survey Plan gives 10 kg and 5 MHz in Section L.4, Figure 3 and Table 2 of Vol. II." & vbCr & _
        "E. B. White wrote (a) items . . . and C2/ISR links the Night Watch desk."
    d.TrackRevisions = True
    d.Range(0, 0).Select
    s = s & " ## kt: " & SKW_KtScan()
    s = s & " groups=" & Replace(SKW_KtGroups(), vbLf, " ; ")
    Load frmSKWKeep
    s = s & " ## first: " & frmSKWKeep.TestState()
    s = s & " ## parts: " & frmSKWKeep.TestPress("open:5")
    frmSKWKeep.TestPress "open:1"
    s = s & " ## show: " & frmSKWKeep.TestPress("show:0")
    s = s & " ## brand: " & frmSKWKeep.TestBrand()
    frmSKWKeep.TestPress "all"
    s = s & " ## join: " & frmSKWKeep.TestPress("join")
    s = s & " ## after: nbsp=" & TeCount(d, ChrW(160)) & " zwj=" & TeCount(d, ChrW(8205)) & " revs=" & d.Revisions.Count & " left=" & Val(SKW_KtScan())
    Unload frmSKWKeep
    d.Undo 1
    s = s & " ## undone: nbsp=" & TeCount(d, ChrW(160)) & " zwj=" & TeCount(d, ChrW(8205))
    stage = "changed"
    SKW_KtScan
    SKW_KtTickAll True
    d.Range(0, 0).InsertBefore "Now "
    s = s & " ## changed: " & SKW_KtJoin()
    d.Close SaveChanges:=0
    ' Capitals
    stage = "caps"
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Text = "Program Overview" & vbCr & _
        "The Kestrel team met. Our Program will grow in Section L.4 and the Section below." & vbCr & _
        "The Night Watch Office said the Schedule is late. NASA helps." & vbCr & _
        "We sell the Widget. We ship the Widget. We fix the Widget." & vbCr & _
        "Send the Report now." & vbCr & "x"
    d.Paragraphs(1).Style = d.Styles(wdStyleHeading1)
    Set t = d.Tables.Add(d.Paragraphs(6).Range, 1, 1)
    t.Cell(1, 1).Range.Text = "See the Budget line."
    dd = SKW_XsDataDir(d)
    If Len(dd) > 0 Then
        If Len(Dir$(dd & "\proper_nouns_word.json")) > 0 Then Kill dd & "\proper_nouns_word.json"
    End If
    s = s & " ## caps=" & TeCaps(d) & " ##"
    stage = "proper"
    Set r = d.Paragraphs(3).Range
    i = InStr(r.Text, "Schedule")
    d.Range(r.Start + i + 1, r.Start + i + 1).Select
    s = s & " ## proper: " & SKW_AddAsProperNoun()
    If Len(dd) > 0 Then
        txt = SKW_ReadUtf8(dd & "\proper_nouns_word.json")
        s = s & " ## file=format=" & IIf(InStr(txt, """format"": 1") > 0, "1", "?") & " word=" & IIf(InStr(txt, """word"": ""Schedule""") > 0, "Schedule", "?")
    Else
        s = s & " ## file=no data folder"
    End If
    s = s & " ## caps2=" & TeCaps(d) & " ##"
    stage = "fix"
    s = s & " ## fix: " & Replace(SKW_FixCapitals(False), vbCr, " / ")
    s = s & " ## fixed: revs=" & d.Revisions.Count & " comments=" & d.Comments.Count
    If d.Comments.Count > 0 Then s = s & " note=" & d.Comments(1).Range.Text
    d.Revisions.AcceptAll
    s = s & " text=" & Replace(d.Content.Text, vbCr, " / ")
    d.Close SaveChanges:=0
    stage = "here"
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Text = "Send the Report now."
    d.Range(11, 11).Select
    s = s & " ## here: " & SKW_MakeLowerCaseHere() & " revs=" & d.Revisions.Count
    d.Close SaveChanges:=0
    SKW_TeForget
    TW_TechEdit143 = s
    Exit Function
Bad:
    TW_TechEdit143 = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    Unload frmSKWKeep
    d.Close SaveChanges:=0
End Function

' 1.46.0 (M-TF, app 4.249.0): Mark Wrong Forms comments each Never write form from the linked effort's Wall of Truth
' ("tf" publish: PoP never POP or Pop; Kestrel Ground Station never Kestral Ground Station). Fictional (Kestrel).
Public Function TW_WrongForms146() As String
    Dim d As Object, s As String, stage As String, x As Object, n As Long, i As Long
    SKW_Quiet = True
    SKW_ForgetEffort
    On Error GoTo Bad
    stage = "rules"
    s = "rules=" & SKW_Rows("Right forms").Count & " case=" & SKW_TfCaseOnly("POP", "PoP") & "/" & SKW_TfCaseOnly("Kestral Ground Station", "Kestrel Ground Station") & _
        " note=" & SKW_TfNote("POP", "PoP") & " | " & SKW_TfNote("Kestral Ground Station", "Kestrel Ground Station")
    stage = "places"
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Text = "The PoP starts in May. The POP ends in June; the Pop is one year." & vbCr & _
        "POPULAR words and pop music are not marked. The Kestral Ground Station and the kestral ground station track it." & vbCr & _
        "The Kestrel Ground Station is right."
    s = s & " ## places="
    For Each x In SKW_TfPlaces(d, n)
        s = s & "[" & x("wrong") & ">" & x("right") & "]"
    Next
    s = s & " read=" & n
    stage = "mark"
    s = s & " ## mark: " & SKW_MarkWrongForms()
    s = s & " ## comments=" & d.Comments.Count & " revs=" & d.Revisions.Count
    If d.Comments.Count > 0 Then s = s & " first=" & d.Comments(1).Scope.Text & ":" & d.Comments(1).Range.Text
    s = s & " scopes="
    For i = 1 To d.Comments.Count
        s = s & "[" & d.Comments(i).Scope.Text & "]"
    Next
    s = s & " ## again: " & SKW_MarkWrongForms() & " comments=" & d.Comments.Count
    stage = "undo"
    d.Undo 1
    s = s & " ## undone=" & d.Comments.Count & " text=" & (InStr(d.Content.Text, "The POP ends") > 0)
    d.Close SaveChanges:=0
    stage = "clean"
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.Content.Text = "The PoP and the Kestrel Ground Station are right."
    s = s & " ## clean: " & SKW_MarkWrongForms()
    d.Close SaveChanges:=0
    TW_WrongForms146 = s
    Exit Function
Bad:
    TW_WrongForms146 = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    d.Close SaveChanges:=0
End Function

' 1.53.0: a Never write form with a caret (in^3 for a raised 3) is found; Word's Find read ^3 as a code and missed it. cm^2 is
' not m^2 (a letter before it). Fictional.
Public Function TW_WrongFormsCaret153() As String
    Dim d As Object, s As String, stage As String, x As Object, n As Long, i As Long
    SKW_Quiet = True
    SKW_ForgetEffort
    On Error GoTo Bad
    stage = "places"
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Text = "The Kestrel tank holds 40 in^3 of fuel and the bay is 12 m^2; the hatch is 3 cm^2. The spare holds 40 in" & ChrW(179) & "."
    s = "places="
    For Each x In SKW_TfPlaces(d, n)
        s = s & "[" & x("wrong") & ">" & (x("right") = "in" & ChrW(179) Or x("right") = "m" & ChrW(178)) & "]"
    Next
    s = s & " read=" & n
    stage = "mark"
    s = s & " ## mark: " & SKW_MarkWrongForms()
    s = s & " ## comments=" & d.Comments.Count & " revs=" & d.Revisions.Count & " scopes="
    For i = 1 To d.Comments.Count
        s = s & "[" & d.Comments(i).Scope.Text & "]"
    Next
    s = s & " text=" & (InStr(d.Content.Text, "40 in^3 of fuel") > 0)
    d.Close SaveChanges:=0
    TW_WrongFormsCaret153 = s
    Exit Function
Bad:
    TW_WrongFormsCaret153 = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    d.Close SaveChanges:=0
End Function

' 1.54.0 (M-UP, with Stationkeeper 4.279.0): Fix Dashes and Numbers' Unit powers group. in^3, s^-1 and a table's ft^2 lose
' the ^ and the power is set superscript; x^2 and m^ 2 are left alone; one Undo puts them back. Fictional.
Public Function TW_UnitPowers154() As String
    Dim d As Object, s As String, stage As String, r As Object, tb As Object
    SKW_Quiet = True
    SKW_TeForget
    On Error GoTo Bad
    stage = "scan"
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Text = "The Kestrel tank holds 40 in^3 of fuel at 3 s^-1. Solve x^2 + 1 and m^ 2." & vbCr & "After the table."
    Set tb = d.Tables.Add(d.Paragraphs(2).Range, 1, 1)
    tb.Cell(1, 1).Range.Text = "Bay 5 ft^2"
    s = "tf: " & SKW_TfScan()
    s = s & " ## groups=" & Replace(SKW_TfGroups(), vbLf, " ; ")
    stage = "fix"
    SKW_TfTickGroup "upow", True
    s = s & " ## fix: " & SKW_TfJoin()
    s = s & " ## text=" & Replace(Replace(d.Content.Text, vbCr, " / "), Chr$(7), "")
    Set r = d.Content.Duplicate
    s = s & " ## sup="
    With r.Find
        .Text = "in3"
        .MatchCase = True
        If .Execute Then s = s & "[in=" & CBool(r.Characters(1).Font.Superscript) & ",3=" & CBool(r.Characters(3).Font.Superscript) & "]"
    End With
    Set r = d.Content.Duplicate
    With r.Find
        .Text = "s-1"
        .MatchCase = True
        If .Execute Then s = s & "[-1=" & (CBool(r.Characters(2).Font.Superscript) And CBool(r.Characters(3).Font.Superscript)) & "]"
    End With
    Set r = tb.Range.Duplicate
    With r.Find
        .Text = "ft2"
        .MatchCase = True
        If .Execute Then s = s & "[ft2=" & CBool(r.Characters(3).Font.Superscript) & "]"
    End With
    d.Undo 1
    s = s & " ## undone=" & (InStr(d.Content.Text, "40 in^3 of fuel") > 0 And InStr(d.Content.Text, "5 ft^2") > 0)
    d.Close SaveChanges:=0
    TW_UnitPowers154 = s
    Exit Function
Bad:
    TW_UnitPowers154 = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    d.Close SaveChanges:=0
End Function

' 1.46.0: with no effort linked there are no right forms.
Public Function TW_WrongFormsNone146() As String
    Dim d As Object
    SKW_Quiet = True
    SKW_ForgetEffort
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.Content.Text = "The POP ends in June."
    TW_WrongFormsNone146 = SKW_MarkWrongForms() & " comments=" & d.Comments.Count
    d.Close SaveChanges:=0
End Function


' ---------------------------------------------------------------------
' 1.50.0 (TE5 to TE7 of claude/stationkeeper-technical-editing-direction.md, "Later groups"). Run with Effort B linked at
' revision 10, published with the "te5" rules: Fix Dashes and Numbers, Fix List Punctuation, Fix Heading Case. Fictional
' Kestrel text only.
' ---------------------------------------------------------------------
Public Function TW_TeFix150() As String
    Dim d As Object, s As String, stage As String, i As Long
    SKW_Quiet = True
    SKW_ForgetEffort
    SKW_TeForget
    On Error GoTo Bad
    stage = "dashes"
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Text = "The team ran tests -- each one passed. Pages 10-20 cover the plan, from 5-8 weeks. We re-use the models, " & _
        "e.g. the highly-reliable one, with real time data. The array weighs 5 KG and two kg extra. The U.S. office and the US team met. FAR 52.212-4 stays. See Table 2-1 and Figures 2-2 to 2-4."
    d.TrackRevisions = True
    s = "values=" & SKW_TeRuleValue("dash_break", "?") & "/" & SKW_TeRuleValue("us_form", "?") & "/" & SKW_TeRuleValue("heading_case_2", "?")
    s = s & " ## tf: " & SKW_TfScan()
    s = s & " ## groups=" & Replace(SKW_TfGroups(), vbLf, " ; ")
    stage = "form"
    Load frmSKWTeFix
    s = s & " ## first: " & frmSKWTeFix.TestState()
    s = s & " ## brand: " & frmSKWTeFix.TestBrand()
    frmSKWTeFix.TestPress "all"
    s = s & " ## fix: " & frmSKWTeFix.TestPress("join")
    Unload frmSKWTeFix
    s = s & " ## after: revs=" & d.Revisions.Count & " text=" & Replace(d.Content.Text, vbCr, " / ")
    d.Undo 1
    s = s & " ## undone: " & (InStr(d.Content.Text, "tests -- each") > 0)
    stage = "changed"
    SKW_TfScan
    SKW_TfTickAll True
    d.TrackRevisions = False
    d.Content.InsertBefore "Kestrel. "
    s = s & " ## changed: " & SKW_TfJoin()
    d.Close SaveChanges:=0
    ' Fix List Punctuation
    stage = "lists"
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Text = "The plan has three parts." & vbCr & "survey the site;" & vbCr & "map the shore; and" & vbCr & "report the findings" & vbCr & _
        "Each part has its own lead."
    For i = 2 To 4
        d.Paragraphs(i).Range.ListFormat.ApplyBulletDefault
    Next
    d.TrackRevisions = True
    s = s & " ## lists=" & SKW_TeListEdits(d).Count
    s = s & " ## lfix: " & Replace(SKW_FixListPunctuation(False), vbCr, " / ")
    s = s & " ## lafter: revs=" & (d.Revisions.Count > 0) & " comments=" & d.Comments.Count & " track=" & d.TrackRevisions
    d.TrackRevisions = False
    d.Revisions.AcceptAll
    s = s & " text=" & Replace(d.Content.Text, vbCr, " / ")
    d.Close SaveChanges:=0
    ' Fix Heading Case
    stage = "heads"
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Text = "Kestrel survey plan overview" & vbCr & "Scope Of The Work" & vbCr & "2.1 Section L.4 Of The Plan" & vbCr & _
        "The Kestrel team wrote the plan." & vbCr & "SUMMARY OF CHANGES"
    d.Paragraphs(1).Style = d.Styles(wdStyleHeading1)
    d.Paragraphs(2).Style = d.Styles(wdStyleHeading2)
    d.Paragraphs(3).Style = d.Styles(wdStyleHeading3)
    d.Paragraphs(5).Style = d.Styles(wdStyleHeading1)
    s = s & " ## cased=" & SKW_TeCased("Scope Of The Work", "Sentence case", CreateObject("Scripting.Dictionary"))
    s = s & " ## hfix: " & Replace(SKW_FixHeadingCase(False), vbCr, " / ")
    s = s & " ## hafter: revs=" & (d.Revisions.Count > 0) & " comments=" & d.Comments.Count
    If d.Comments.Count > 0 Then s = s & " note=" & d.Comments(1).Range.Text
    d.Revisions.AcceptAll
    s = s & " text=" & Replace(d.Content.Text, vbCr, " / ")
    d.Close SaveChanges:=0
    SKW_TeForget
    TW_TeFix150 = s
    Exit Function
Bad:
    TW_TeFix150 = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    Unload frmSKWTeFix
    d.Close SaveChanges:=0
End Function

' ---------------------------------------------------------------------
' 1.59.0 (TW-1 to TW-3 of claude/stationkeeper-technical-editing-direction.md, "One Technical Edit window in Word"). Run
' with Effort B linked at revision 14, published with the "tw" rules. Fictional Kestrel text only.
' ---------------------------------------------------------------------
Public Function TW_TeWindow159() As String
    Dim d As Object, d2 As Object, s As String, stage As String, i As Long, dd As String, q As String, st As String, t0 As Single, secs As Long, r As Object
    SKW_Quiet = True
    SKW_ForgetEffort
    SKW_TeForget
    q = """"
    On Error GoTo Bad
    stage = "setup"
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Text = "The crew said " & q & "ready" & q & " and the the plan holds. We keep 7 crews, power, thermal and data , on 9 kg." & vbCr & _
        "It was reviewed by the board. The crew's bench is 12" & q & " wide."
    d.Footnotes.Add d.Paragraphs(2).Range.Words(3), , "The board's own note."
    d.Content.InsertParagraphAfter
    Set r = d.Range(d.Content.End - 1, d.Content.End - 1)
    d.Fields.Add r, wdFieldEmpty, "QUOTE " & q & "Kestrel" & q, False
    dd = SKW_XsDataDir(d)
    s = "data=" & (Len(dd) > 0)
    SKW_WriteUtf8 dd & "\tech_edit_open.json", "{""format"": 1, ""drafts"": {" & SKW_TeQ(d.Name) & ": {""draft"": ""d7"", ""reviewed"": ""2026-12-23 09:10"", ""level"": ""full"", ""copy"": """", ""open"": [" & _
        "{""rule"": ""passive"", ""title"": ""Passive voice"", ""hit"": ""was reviewed"", ""sentence"": ""It was reviewed by the board."", ""para"": 1, ""fix"": """"}, " & _
        "{""rule"": ""claims"", ""title"": ""Claims"", ""hit"": ""world-class"", ""sentence"": ""A world-class bench stands here."", ""para"": 1, ""fix"": """"}]}}}"
    SKW_WriteUtf8 dd & "\tech_edit_word.json", "{""format"": 1, ""drafts"": {""Other.docx"": {""draft"": ""d0"", ""at"": ""2026-12-20T10:00:00"", ""by"": ""A"", ""kinds"": []}}}"
    stage = "open"
    st = SKW_TwOpen()
    Load frmSKWTechEdit
    frmSKWTechEdit.Reload st
    s = s & " ## first: " & frmSKWTechEdit.TestState()
    s = s & " ## brand: " & frmSKWTechEdit.TestBrand()
    stage = "by hand"
    SKW_TwShow TwNum("passive#", 1)
    s = s & " ## hand=" & Selection.Text & " ## gone=" & SKW_TwItems("claims#")
    stage = "quotes"
    SKW_TwShow TwNum("quotes", 1)
    s = s & " ## show=" & Selection.Text
    frmSKWTechEdit.TestPress "open:" & TwLine("quotes")
    frmSKWTechEdit.TestPress "tick"
    s = s & " ## quotes: " & frmSKWTechEdit.TestPress("fix")
    st = d.Content.Text & d.StoryRanges(wdFootnotesStory).Text
    s = s & " ## qtext=revs=" & d.Revisions.Count & " curly=" & (Len(st) - Len(Replace(Replace(Replace(st, ChrW(8220), ""), ChrW(8221), ""), ChrW(8217), ""))) & _
        " inch=" & (InStr(st, "12" & q & " wide") > 0) & " field=" & (InStr(d.Fields(1).Code.Text, q & "Kestrel" & q) > 0)
    stage = "words"
    SKW_TwTickKind "doubled"
    SKW_TwTickKind "space_punct"
    SKW_TwTickKind "serial_comma"
    SKW_TwTickKind "numbers_small"
    s = s & " ## words: status=" & SKW_TwFix()
    s = s & " ## wtext=revs=" & (d.Revisions.Count > 0) & " comments=" & d.Comments.Count & " track=" & d.TrackRevisions
    Set d2 = Documents.Add
    d2.Content.FormattedText = d.Content.FormattedText
    d2.Revisions.AcceptAll
    s = s & " text=" & Replace(Replace(d2.Content.Text, vbCr, " / "), Chr$(5), "")
    d2.Close SaveChanges:=0
    d.Activate
    d.Undo 1
    s = s & " ## undone=" & (d.Revisions.Count = 0 And InStr(d.Content.Text, "the the plan") > 0)
    stage = "changed"
    SKW_TwAgain
    SKW_TwTickKind "doubled"
    d.Content.InsertBefore "Kestrel. "
    s = s & " ## changed: " & SKW_TwFix()
    s = s & " ## file=" & SKW_ReadUtf8(dd & "\tech_edit_word.json")
    stage = "units"
    d.Content.InsertBefore "In the 1990s it held 5kg in 12" & ChrW(8221) & " pipe. "
    SKW_TwAgain
    SKW_TwTickKind "unit_space"
    SKW_TwTickKind "feet_inches"
    s = s & " ## units: " & SKW_TwFix()                    ' on its own line: Word's text beside it is read before the fix
    s = s & " text=" & Replace(Left$(d.Content.Text, 39), q, "in.")
    Unload frmSKWTechEdit
    d.Close SaveChanges:=0
    stage = "long"
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    st = ""
    For i = 1 To 3000
        st = st & "The Kestrel crew keeps its plan for the bench, the runway and the tower, and " & i & " parts wait on the shelf until the next flight. " & _
            "Each one was checked by hand" & IIf(i Mod 10 = 0, " and said " & q & "ready" & q, "") & ". The array weighs 12 kg." & vbCr
    Next
    d.Content.Text = st
    t0 = Timer
    SKW_TwOpen
    secs = CLng(Timer - t0)
    If secs < 0 Then secs = secs + 86400
    s = s & " ## long=" & secs & " s left=" & (UBound(Split(SKW_TwItems("quotes"), vbLf)) + 1)
    d.Close SaveChanges:=0
    Kill dd & "\tech_edit_open.json"
    Kill dd & "\tech_edit_word.json"
    SKW_TeForget
    TW_TeWindow159 = s
    Exit Function
Bad:
    TW_TeWindow159 = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    Unload frmSKWTechEdit
    d.Close SaveChanges:=0
    Kill dd & "\tech_edit_open.json"
    Kill dd & "\tech_edit_word.json"
End Function

' The number of a kind's n-th place, and the kind's line in the window (from 0; By Hand's heading not counted).
Private Function TwNum(ByVal kind As String, ByVal n As Long) As Long
    TwNum = CLng(Split(Split(SKW_TwItems(kind), vbLf)(n - 1), "|")(0))
End Function

Private Function TwLine(ByVal kind As String) As Long
    Dim v As Variant, i As Long
    TwLine = -1
    For Each v In Split(SKW_TwKinds(), vbLf)
        If Split(v, "|")(0) = kind Then TwLine = i: Exit Function
        i = i + 1
    Next
End Function

' 1.72.0 (LD-3): the Technical Edit window on a made-up Kestrel deck, in PowerPoint: what it lists, Show, two fixes into one
' copy, the letters' formats, the comment, the list of changes, notes, By Hand and the report to the app. path: the deck to make.
Public Function TW_DeckTe172(ByVal path As String) As String
    Dim p As Object, c As Object, x As Object, sl As Object, sh As Object, w As Object, xl As Object, wb As Object
    Dim s As String, stage As String, st As String, dd As String, q As String, i As Long, n As Long
    SKW_Quiet = True
    SKW_ForgetEffort
    SKW_TeForget
    q = """"
    On Error GoTo Bad
    stage = "setup"
    Set mPP = CreateObject("PowerPoint.Application")
    mPPMine = (mPP.Presentations.Count = 0)
    Set p = mPP.Presentations.Add(-1)
    Set sl = p.Slides.AddSlide(1, p.Designs(1).SlideMaster.CustomLayouts(2))
    sl.Shapes(1).TextFrame.TextRange.Text = "Kestrel Overview"
    sl.Shapes(2).TextFrame.TextRange.Text = "The crew said " & q & "ready" & q & " and the the plan holds." & vbCr & "It was reviewed by the board."
    sl.Shapes(2).TextFrame.TextRange.Find("plan").Font.Bold = -1
    sl.Shapes(2).TextFrame.TextRange.Find("crew").Font.Italic = -1
    Set sl = p.Slides.AddSlide(2, p.Designs(1).SlideMaster.CustomLayouts(6))
    sl.Shapes(1).TextFrame.TextRange.Text = "Test Plan"
    Set sh = sl.Shapes.AddTable(2, 2, 60, 160, 400, 80)
    sh.Table.Cell(1, 1).Shape.TextFrame.TextRange.Text = "Item"
    sh.Table.Cell(1, 2).Shape.TextFrame.TextRange.Text = "Mass of the the bench"
    sl.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text = "Say the the plan twice."
    sl.SlideShowTransition.Hidden = -1
    Set sl = p.Slides.AddSlide(3, p.Designs(1).SlideMaster.CustomLayouts(6))
    sl.Shapes(1).TextFrame.TextRange.Text = "Results"
    Set sh = sl.Shapes.AddSmartArt(mPP.SmartArtLayouts(1), 80, 160, 400, 200)
    sh.SmartArt.AllNodes(1).TextFrame2.TextRange.Text = "Build the the bench"
    p.SaveAs path
    Set SKP_TestDeck = p
    dd = SKW_XsDataDir(p)
    s = "data=" & (Len(dd) > 0)
    SKW_WriteUtf8 dd & "\tech_edit_open.json", "{""format"": 1, ""drafts"": {" & SKW_TeQ(p.Name) & ": {""draft"": ""k7"", ""reviewed"": ""2026-12-28 09:10"", ""level"": ""full"", ""copy"": """", ""open"": [" & _
        "{""rule"": ""passive"", ""title"": ""Passive voice"", ""hit"": ""was reviewed"", ""sentence"": ""It was reviewed by the board."", ""para"": 1, ""fix"": """", " & _
        """slide"": 1, ""slide_id"": " & p.Slides(1).SlideID & ", ""shape"": " & p.Slides(1).Shapes(2).Id & ", ""in"": ""text"", ""row"": 0, ""col"": 0, ""hidden"": false}]}}}"
    SKW_WriteUtf8 dd & "\tech_edit_word.json", "{""format"": 1, ""drafts"": {""Other.docx"": {""draft"": ""d0"", ""at"": ""2026-12-20T10:00:00"", ""by"": ""A"", ""kinds"": []}}}"
    stage = "open"
    st = SKP_TwOpen()
    SKW_TeForDeck = True
    Set w = New frmSKWTechEdit
    SKW_TeForDeck = False
    w.Reload st
    s = s & " ## first: " & w.TestState() & " ## brand: " & w.TestBrand() & " saved=" & (p.Saved <> 0)
    stage = "show"
    s = s & " ## show=" & SKP_TwShow(TpNum("doubled", 1)) & " sel=[" & mPP.ActiveWindow.Selection.TextRange.Text & "]"
    s = s & " ## table=" & SKP_TwShow(TpNum("doubled", 2)) & " slide=" & mPP.ActiveWindow.View.Slide.SlideIndex
    s = s & " ## hand=" & SKP_TwShow(TpNum("passive#", 1)) & " sel=[" & mPP.ActiveWindow.Selection.TextRange.Text & "]"
    stage = "fix"
    SKP_TwTickKind "doubled"
    SKP_TwTickKind "quotes"
    s = s & " ## fix: " & SKP_TwFix()
    For Each x In mPP.Presentations
        If InStr(x.Name, " - edited ") > 0 Then n = n + 1: Set c = x
    Next
    s = s & " ## copies=" & n & " first deck: saved=" & (p.Saved <> 0) & " kept=" & (InStr(p.Slides(1).Shapes(2).TextFrame.TextRange.Text, "the the plan") > 0)
    stage = "copy"
    Set x = c.Slides(1).Shapes(2).TextFrame.TextRange
    st = Replace(Replace(x.Text, ChrW(8220), "<"), ChrW(8221), ">")
    s = s & " ## copy=" & Replace(st, vbCr, " / ") & " bold=" & BoldWords(x) & " cell=" & c.Slides(2).Shapes(2).Table.Cell(1, 2).Shape.TextFrame.TextRange.Text & _
        " art=" & c.Slides(3).Shapes(2).SmartArt.AllNodes(1).TextFrame2.TextRange.Text & " notes=" & c.Slides(2).NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text
    s = s & " ## comments=" & c.Slides(1).Comments.Count & "/" & c.Slides(2).Comments.Count & "/" & c.Slides(3).Comments.Count & " says=" & Replace(Replace(c.Slides(1).Comments(1).Text, vbCr, " / "), vbLf, "")
    stage = "notes"
    SKP_TwTickKind "n:doubled"
    s = s & " ## second: " & SKP_TwFix()
    n = 0
    For Each x In mPP.Presentations
        If InStr(x.Name, " - edited ") > 0 Then n = n + 1
    Next
    s = s & " ## copies=" & n & " notes=" & c.Slides(2).NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text & " comments=" & c.Slides(2).Comments.Count & " saved=" & (c.Saved <> 0)
    stage = "form"
    w.Reload SKP_TwAgain("")
    s = s & " ## again: " & w.TestState()
    stage = "list"
    Set xl = CreateObject("Excel.Application")
    Set wb = xl.Workbooks.Open(SKP_TcListPath(c), 0, True)
    With wb.Worksheets(1)
        s = s & " ## list=" & .Cells(.Rows.Count, 1).End(-4162).Row - 1 & " rows"
        For i = 1 To 7
            s = s & "|" & .Cells(1, i).Value
        Next
        s = s & " ## row=" & .Cells(2, 1).Value & "|" & .Cells(2, 4).Value & "|" & .Cells(2, 7).Value
    End With
    wb.Close False
    xl.Quit
    Set xl = Nothing
    s = s & " ## file=" & SKW_ReadUtf8(dd & "\tech_edit_word.json")
    GoTo Tidy
Bad:
    s = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    Resume Tidy
Tidy:
    On Error Resume Next
    SKW_TeForDeck = False
    Unload w
    If Not xl Is Nothing Then xl.DisplayAlerts = False: xl.Quit
    c.Saved = -1
    c.Close
    p.Saved = -1
    Kill dd & "\tech_edit_open.json"
    Kill dd & "\tech_edit_word.json"
    SKW_TeForget
    TW_CloseDeck
    TW_DeckTe172 = s
End Function

Private Function BoldWords(ByVal tr As Object) As String
    Dim r As Object
    For Each r In tr.Runs
        If r.Font.Bold <> 0 Then BoldWords = BoldWords & "[" & r.Text & "]"
        If r.Font.Italic <> 0 Then BoldWords = BoldWords & "(" & r.Text & ")"
    Next
End Function

Private Function TpNum(ByVal kind As String, ByVal n As Long) As Long
    TpNum = CLng(Split(Split(SKP_TwItems(kind), vbLf)(n - 1), "|")(0))
End Function

' The deck kinds with something found, as name found/fixed/left.
Private Function TpFormat() As String
    Dim v As Variant, a As Variant
    For Each v In Split(SKP_TwKinds(), vbLf)
        a = Split(v, "|")
        If Left$(a(0), 5) = "deck:" Then TpFormat = TpFormat & "[" & a(0) & " " & a(2) & "/" & a(3) & "/" & a(4) & "]"
    Next
End Function

' 1.72.0 (LD-4): the window's Format group on the deck of 1.5.0 (SKP_TestDeck): not checked at first, one check, all of them,
' then five kinds fixed into one copy. The copy's path is at the end, for TW_Inspect3.
Public Function TW_DeckFormat172() As String
    Dim p As Object, c As Object, x As Object, s As String, stage As String, n As Long, v As Variant, path As String, t0 As Single
    SKW_Quiet = True
    SKW_TeForget
    Set p = SKP_TestDeck
    On Error GoTo Bad
    stage = "open"
    s = "open: " & SKP_TwOpen() & " ## first=" & TpFormat() & " word=" & SKP_TwAgainWord("deck:pictures")
    stage = "one"
    path = SKP_TwAgain("deck:pictures")
    s = s & " ## one=" & TpFormat() & " line=" & path
    stage = "all"
    t0 = Timer
    SKP_TwAgain "deck:all"
    s = s & " ## all=" & TpFormat() & " secs=" & CLng(Timer - t0)
    stage = "fix"
    For Each v In Array("deck:pictures", "deck:places", "deck:tables", "deck:language", "deck:footer")
        SKP_TwTickKind CStr(v)
    Next
    s = s & " ## fix: " & SKP_TwFix()
    For Each x In p.Application.Presentations
        If InStr(x.Name, " - edited ") > 0 Then n = n + 1: Set c = x
    Next
    s = s & " ## after=" & TpFormat() & " copies=" & n & " comments=" & c.Slides(2).Comments.Count & " test=" & (SKP_TestDeck Is p)
    path = c.FullName
    GoTo Tidy
Bad:
    s = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    Resume Tidy
Tidy:
    On Error Resume Next
    Set SKP_TestDeck = p
    c.Saved = -1
    c.Close
    TW_DeckFormat172 = s & " ## copy=" & path
End Function

' 1.48.0 (M-XR, app 4.253.0 XR3): Apply Cross-reference Fixes on a fictional Kestrel draft saved in an effort folder with
' the app's xref_fixes.json: a broken reference pointed at a heading (Word's own cross-reference, as text), a typed
' "Figure 1" linked to its caption, a typed section number skipped (the headings have no number), a gone sentence skipped.
Public Function TW_XRef148(ByVal arg As String) As String
    Dim s As String, stage As String, fso As Object, eff As String, d As Object, r As Object, j As String, f As Object
    Dim prevLink As String, out As String, refs As String, q As String
    SKW_Quiet = True
    On Error GoTo Bad
    stage = "setup"
    prevLink = SK_LinkFolder()
    SK_SetLinkFolder ""
    Set fso = CreateObject("Scripting.FileSystemObject")
    eff = arg & "\Kestrel Effort"
    If fso.FolderExists(eff) Then fso.DeleteFolder eff, True
    fso.CreateFolder eff
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Delete
    d.Content.InsertAfter "Introduction" & vbCr & "Ground segment" & vbCr & "Figure " & vbCr & _
        "See  for the staffing." & vbCr & "Operators work as described in Figure 1 today." & vbCr & "Teams follow Section 1.1 now."
    d.Paragraphs(1).Style = d.Styles(wdStyleHeading1)
    d.Paragraphs(2).Style = d.Styles(wdStyleHeading2)
    d.Paragraphs(3).Style = d.Styles(wdStyleCaption)
    Set r = d.Paragraphs(3).Range: r.MoveEnd 1, -1: r.Collapse 0
    d.Fields.Add r, -1, "SEQ Figure \* ARABIC", False
    Set r = d.Paragraphs(3).Range: r.MoveEnd 1, -1: r.Collapse 0
    r.InsertAfter ". Kestrel ground station"
    Set r = d.Paragraphs(4).Range: r.SetRange r.Start + 4, r.Start + 4
    d.Fields.Add r, -1, "REF _Ref299999999 \h", False
    d.Fields.Update
    d.SaveAs2 FileName:=eff & "\Kestrel Volume 2 draft 3.docx", FileFormat:=wdFormatXMLDocument
    s = "built: p3=[" & Replace(d.Paragraphs(3).Range.Text, vbCr, "") & "] p4=[" & Replace(d.Paragraphs(4).Range.Text, vbCr, "") & "]"
    stage = "none"
    s = s & " ## none: " & Left$(SKW_ApplyCrossReferenceFixes("all"), 3)
    fso.CreateFolder eff & "\Stationkeeper Data"
    q = Replace(d.Paragraphs(4).Range.Text, vbCr, "")
    j = "{'format': 1, 'written': '2026-12-20 10:00', 'drafts': {'Kestrel Volume 2 draft 3.docx': {'checked': '2026-12-20 10:00', 'copy': '', 'fixes': [" & _
        "{'key': 'a', 'do': 'relink', 'para': 4, 'context': '" & q & "', 'shown': 'Error! Reference source not found.', 'old': '_Ref299999999', 'typed': '', 'as': 'text', " & _
        "'target': {'kind': 'heading', 'label': 'Section', 'number': '1.1', 'text': 'Ground segment', 'bookmark': ''}}, " & _
        "{'key': 'b', 'do': 'link', 'para': 5, 'context': 'Operators work as described in Figure 1 today.', 'shown': 'Figure 1', 'old': '', 'typed': 'Figure 1', 'as': 'label_number', " & _
        "'target': {'kind': 'caption', 'label': 'Figure', 'number': '1', 'text': 'Figure 1. Kestrel ground station', 'bookmark': ''}}, " & _
        "{'key': 'c', 'do': 'link', 'para': 6, 'context': 'Teams follow Section 1.1 now.', 'shown': 'Section 1.1', 'old': '', 'typed': '1.1', 'as': 'number', " & _
        "'target': {'kind': 'heading', 'label': 'Section', 'number': '1.1', 'text': 'Ground segment', 'bookmark': ''}}, " & _
        "{'key': 'd', 'do': 'update', 'para': 9, 'context': 'A sentence the draft no longer has.', 'shown': 'Table 4', 'old': '_Ref200000009', 'typed': '', 'as': 'label_number', 'target': null}" & _
        "]}}}"
    SKW_WriteUtf8 eff & "\Stationkeeper Data\xref_fixes.json", Replace(j, "'", """")
    stage = "found"
    s = s & " ## file=[" & Mid$(SKW_XrFile(d), Len(eff) + 2) & "]"
    stage = "apply"
    out = Replace(SKW_ApplyCrossReferenceFixes("all"), vbCr, " / ")
    s = s & " ## apply: " & out & " ## " & ReportText()
    CloseReport
    d.Activate
    stage = "after"
    For Each f In d.Fields
        If f.Type = wdFieldRef Then
            If f.Code.Revisions.Count = 0 Then
                refs = refs & "[" & Trim$(f.Result.Text) & "]"
            ElseIf f.Code.Revisions(1).Type <> wdRevisionDelete Then
                refs = refs & "[" & Trim$(f.Result.Text) & "]"
            End If
        End If
    Next
    s = s & " ## refs=" & refs & " tracked=" & (d.Revisions.Count > 0) & " track=" & d.TrackRevisions
    s = s & " ## p6=[" & Replace(d.Paragraphs(6).Range.Text, vbCr, "") & "]"
    d.Close SaveChanges:=0
    SK_SetLinkFolder prevLink
    TW_XRef148 = s
    Exit Function
Bad:
    TW_XRef148 = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    SK_SetLinkFolder prevLink
    d.Close SaveChanges:=0
End Function

' 1.57.0 (M-OP, app 4.315.0 BD-E): Show Choices on Purpose and Take Out Stationkeeper's Comments on a fictional Kestrel
' draft saved in an effort folder with the app's on_purpose.json; a person's own comment is in it too.
Public Function TW_OnPurpose157(ByVal arg As String) As String
    Dim s As String, stage As String, fso As Object, eff As String, d As Object, j As String, c As Object, r As Object
    Dim prevLink As String, was As String, scopes As String, ours As Long, msg As String, n As Long, f2 As String
    SKW_Quiet = True
    On Error GoTo Bad
    stage = "setup"
    prevLink = SK_LinkFolder()
    SK_SetLinkFolder ""
    Set fso = CreateObject("Scripting.FileSystemObject")
    eff = arg & "\Kestrel Effort"
    If fso.FolderExists(eff) Then fso.DeleteFolder eff, True
    fso.CreateFolder eff
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Delete
    d.Content.InsertAfter "Introduction" & vbCr & "Our team flies the kestrel from one GCS in every season." & vbCr & _
        "The Ground Control Station (GCS) sits beside the runway." & vbCr & "Crews rest between flights."
    Set r = d.Paragraphs(4).Range: r.MoveEnd 1, -1
    d.Comments.Add r, "Is this right?"
    r.Start = r.End - 8                                 ' a person's own that starts and ends like the app's
    d.Comments.Add r, "On purpose: we say this twice. Please keep it this way."
    d.TrackRevisions = True
    d.SaveAs2 FileName:=eff & "\Kestrel Volume 2 draft 3.docx", FileFormat:=wdFormatXMLDocument
    was = d.Content.Text
    stage = "none"
    msg = SKW_ShowChoicesOnPurpose("")
    n = d.Comments.Count - 2
    s = "none: " & msg & " n=" & n
    fso.CreateFolder eff & "\Stationkeeper Data"
    j = "{'format': 1, 'written': '2026-12-23 10:00', 'volumes': {'Volume I': {'draft': 'other.docx', 'checked': '2026-12-23 10:00', 'undone': 0, 'choices': []}, " & _
        "'Volume II': {'draft': 'Kestrel Volume 2 draft 3.docx', 'checked': '2026-12-23 10:00', 'undone': 0, 'choices': [" & _
        "{'term': 'GCS', 'para': 2, 'context': 'flies the kestrel from one GCS in every season.', 'at': 27, 'find': 'GCS', 'comment': 'On purpose: GCS is left as the acronym here. Executives read it. Please keep it this way. (Dana Reed, Dec 23)'}, " & _
        "{'term': 'GCS', 'para': 3, 'context': 'The Ground Control Station (GCS) sits beside', 'at': 4, 'find': 'Ground Control Station (GCS)', 'comment': 'On purpose: GCS is spelled out here. Please keep it this way.'}, " & _
        "{'term': 'QRV', 'para': 9, 'context': 'The QRV docks at dusk.', 'at': 4, 'find': 'QRV', 'comment': 'On purpose: QRV is left as the acronym here. Please keep it this way.'}]}}}"
    SKW_WriteUtf8 eff & "\Stationkeeper Data\on_purpose.json", Replace(j, "'", """")
    stage = "show"
    msg = SKW_ShowChoicesOnPurpose("")
    s = s & " ## show: " & msg
    For Each c In d.Comments
        If c.Author = "Stationkeeper" And c.Initial = "SK" Then
            ours = ours + 1
            scopes = scopes & "[" & Replace(c.Scope.Text, Chr$(5), "") & "]"
        End If
    Next
    s = s & " ## scopes=" & scopes & " ours=" & ours & " text=" & (Replace(d.Content.Text, Chr$(5), "") = Replace(was, Chr$(5), "")) & _
        " revs=" & d.Revisions.Count & " track=" & d.TrackRevisions
    s = s & " author=" & d.Comments(1).Author & "/" & d.Comments(1).Initial
    stage = "again"
    msg = SKW_ShowChoicesOnPurpose("")
    s = s & " ## again: " & msg & " n=" & d.Comments.Count
    stage = "out"
    msg = SKW_TakeOutComments()
    s = s & " ## out: " & msg & " left="
    For Each c In d.Comments
        s = s & "[" & c.Range.Text & "]"
    Next
    s = s & " text=" & (Replace(d.Content.Text, Chr$(5), "") = Replace(was, Chr$(5), ""))
    d.Undo 1
    s = s & " ## undone=" & d.Comments.Count
    stage = "reply"
    n = 0
    On Error Resume Next
    d.Comments(1).Replies.Add d.Comments(1).Range, "Why is it?"
    n = d.Comments(1).Replies.Count
    msg = Err.Number & " " & Err.Description
    Err.Clear
    On Error GoTo Bad
    If n = 0 Then
        s = s & " ## reply: none was added (" & msg & ")"
    Else
        msg = SKW_TakeOutComments()
        s = s & " ## reply: " & msg
    End If
    stage = "vols"
    f2 = eff & "\Kestrel renamed.docx"
    d.SaveAs2 FileName:=f2, FileFormat:=wdFormatXMLDocument
    msg = SKW_ShowChoicesOnPurpose("")
    s = s & " ## vols: " & Replace(msg, vbTab, ";") & " ##"
    d.Close SaveChanges:=0
    SK_SetLinkFolder prevLink
    TW_OnPurpose157 = s
    Exit Function
Bad:
    TW_OnPurpose157 = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    SK_SetLinkFolder prevLink
    d.Close SaveChanges:=0
End Function

' 1.55.0 (with Stationkeeper 4.290.0): the tools' button words in title case, as the menu's.
Public Function TW_Title155() As String
    TW_Title155 = SKW_Title("Write it out here") & "|" & SKW_Title("Keep the acronym") & "|" & SKW_Title("Fix") & "|" & _
        SKW_Title("Pick a row: then fix") & "|" & SKW_Title("Make 3 in^3 right")
End Function

' ---------------------------------------------------------------------
' 1.56.0 (PL-2 and PL-3 of claude/stationkeeper-where-things-stand-direction.md): Fit to Page Limit. Run with Effort B linked
' at revision 13, published with the "pl" limits. Fictional Kestrel text only.
' ---------------------------------------------------------------------
Private Function PfText(ByVal n As Long) As String
    Dim i As Long, s As String
    For i = 1 To n
        s = s & "Kestrel survey team " & i & " maps the shore, records each marker and reports the depth of the channel to the ground station before the tide turns. " & _
            "The crew then checks every reading against the chart, notes any change, and sends the day's survey file to the plan office for review by the lead." & vbCr
    Next
    PfText = s
End Function

Private Function PfVals(ByVal d As Object) As String
    PfVals = Str$(d.Styles("Normal").Font.Size) & "/" & Str$(d.Styles("Normal").ParagraphFormat.SpaceAfter) & "/" & Str$(d.Styles("Heading 1").Font.Size) & "/" & _
        Str$(d.Styles("Heading 1").ParagraphFormat.SpaceAfter) & "/" & Str$(d.Styles("Header").ParagraphFormat.SpaceAfter)
End Function

' The pages of a PDF Word made: its page objects.
Private Function PfPdfPages(ByVal d As Object) As Long
    Dim p As String, n As Integer, b() As Byte, s As String, m As Object
    p = Environ$("TEMP") & "\skw_pagefit156.pdf"
    d.ExportAsFixedFormat OutputFileName:=p, ExportFormat:=wdExportFormatPDF
    n = FreeFile
    Open p For Binary Access Read As #n
    ReDim b(0 To LOF(n) - 1)
    Get #n, , b
    Close #n
    s = StrConv(b, vbUnicode)
    Set m = CreateObject("VBScript.RegExp")
    m.Global = True
    m.Pattern = "/Type\s*/Page(?![a-zA-Z])"
    PfPdfPages = m.Execute(s).Count
    Kill p
End Function

Public Function TW_PageFit156() As String
    Dim d As Object, s As String, stage As String, c0 As Double, c1 As Double, i As Long, v0 As String, a As Variant
    SKW_Quiet = True
    SKW_ForgetEffort
    On Error GoTo Bad
    stage = "names"
    s = "match=" & SKW_PfVolume("Kestrel_Volume_II_Draft") & "/" & SKW_PfVolume("Vol 3") & "/" & SKW_PfVolume("Volumetric plan") & "/" & _
        SKW_PfMatches("Volume I", "Kestrel Volume I Technical") & "/" & SKW_PfMatches("Volume I", "Kestrel Volume II") & "/" & SKW_PfMatches("Technical volume", "Kestrel Technical r2")
    stage = "make"
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Text = "Kestrel Survey Plan" & vbCr & "Technical Approach" & vbCr & PfText(24) & "Management Approach" & vbCr & PfText(10) & "End of the volume."
    With d.Styles("Normal")
        .Font.Name = "Times New Roman": .Font.Size = 12
        .ParagraphFormat.SpaceBefore = 0: .ParagraphFormat.SpaceAfter = 12: .ParagraphFormat.LineSpacingRule = wdLineSpaceSingle
    End With
    d.PageSetup.LeftMargin = 72: d.PageSetup.RightMargin = 72
    For i = 1 To d.Paragraphs.Count
        d.Paragraphs(i).Style = "Normal"
    Next
    d.Paragraphs(2).Style = "Heading 1"
    d.Paragraphs(2).PageBreakBefore = True
    d.Paragraphs(27).Style = "Heading 1"
    d.Paragraphs(5).Range.Font.Size = 10
    ' One line onto a page past the limit is over it, though it rounds to 3.0: the PDF has a page too many.
    stage = "spill"
    d.Content.InsertAfter vbCr & "One line more."
    SKW_PfScan
    s = s & " ## spill=" & SKW_PfTop() & "/" & SKW_PfOver() & "/" & d.ComputeStatistics(wdStatisticPages)
    d.Content.InsertAfter vbCr & PfText(3) & "End of the volume."
    v0 = PfVals(d)
    s = s & " ## v0=" & v0
    stage = "scan"
    s = s & " ## scan=[" & SKW_PfScan() & "]"
    c0 = SKW_PfPages()
    s = s & " ## same=" & (PfVals(d) = v0) & " ## fixes=" & Replace(SKW_PfFixes(), vbLf, " ; ") & " ## off=" & SKW_PfNotOffered()
    s = s & " ## notcounted=" & SKW_PfNotCounted() & " ## hand=" & Replace(SKW_PfByHand(), vbLf, " ; ")
    s = s & " ## sections=" & Replace(SKW_PfSections(), vbLf, " ; ")
    stage = "again"
    SKW_PfScan False
    s = s & " ## steady=" & (SKW_PfPages() = c0)
    stage = "form"
    Load frmSKWPageFit
    s = s & " ## first: " & frmSKWPageFit.TestState()
    s = s & " ## brand: " & frmSKWPageFit.TestBrand()
    frmSKWPageFit.TestPress "row:0"
    frmSKWPageFit.TestPress "row:1"
    s = s & " ## tighten: " & frmSKWPageFit.TestPress("join")
    c1 = SKW_PfPages()
    s = s & " ## v1=" & PfVals(d) & " hand10=" & d.Paragraphs(5).Range.Font.Size & " less=" & (c1 < c0) & " revs=" & d.Revisions.Count
    stage = "pdf"
    s = s & " ## pdf=" & (PfPdfPages(d) = d.ComputeStatistics(wdStatisticPages))
    stage = "undo"
    s = s & " ## undo1: " & frmSKWPageFit.TestPress("undo")
    s = s & " ## undo2: " & frmSKWPageFit.TestPress("undo")
    s = s & " ## back=" & (PfVals(d) = v0) & "/" & (SKW_PfPages() = c0) & "/" & SKW_PfDoneCount()
    stage = "edited"
    SKW_PfTick "body size", True
    s = s & " ## one: " & (InStr(SKW_PfTighten(), "One fix") > 0)
    d.Content.InsertAfter " Kestrel."
    s = s & " ## editedundo: " & SKW_PfUndo() & " kept=" & (Right$(d.Content.Text, 10) = " Kestrel." & vbCr)
    stage = "changed"
    SKW_PfScan False
    SKW_PfTick "body after", True
    d.Styles("Normal").ParagraphFormat.SpaceAfter = 14
    s = s & " ## changed: " & SKW_PfTighten() & " after=" & d.Styles("Normal").ParagraphFormat.SpaceAfter
    stage = "file"
    s = s & " ## file=" & Replace(SKW_ReadUtf8(SKW_XsDataDir(d) & "\page_count_word.json"), vbCr, "")
    Unload frmSKWPageFit
    d.Close SaveChanges:=0
    TW_PageFit156 = s
    Exit Function
Bad:
    TW_PageFit156 = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    Unload frmSKWPageFit
    d.Close SaveChanges:=0
End Function

' 1.58.0 (M-TS, app 4.332.0): an effort's workbook names the template set it starts from, and that set's own workbook
' beside the Global Standards is read under it. arg: an empty folder. The workbooks are made here (fictional Kestrel).
Public Function TW_TemplateSet158(ByVal folder As String) As String
    Dim s As String, prev As String, prevE As String, stage As String, xl As Object, wb As Object, g As String, e As String, k1 As String
    Dim kind As String, owner As String, starts As String, v As Variant
    SKW_Quiet = True
    On Error GoTo Bad
    prev = SKW_StandardsPath(): prevE = SKW_EffortStdPath()
    SKW_SetEffortStdPath ""
    g = folder & "\Global Standards.xlsx"
    e = folder & "\Kestrel_Effort_Standards.xlsx"
    stage = "books"
    Set xl = CreateObject("Excel.Application")
    xl.DisplayAlerts = False
    Set wb = xl.Workbooks.Add
    TsTab wb, "Read me", "This workbook is|Global Standards"
    TsTab wb, "Settings", "Setting|Value;body_size|11;table_size|9;only_global|yes"
    TsTab wb, "Captions", "Label|Part|Separator;Figure|caption|. "
    TsTab wb, "Phrases", "Phrase|Level;leverage|Avoid"
    TsTab wb, "Fields", "Name|Label;docnum|Document"
    wb.SaveAs g, 51: wb.Close False
    Set wb = xl.Workbooks.Add
    TsTab wb, "Read me", "This workbook is|Global Standards;It belongs to|Programs"
    TsTab wb, "Settings", "Setting|Value;body_size|12;table_size|10"
    TsTab wb, "Captions", "Label|Part|Separator"
    TsTab wb, "Fields", "Name|Label;wrong|Wrong"
    wb.SaveAs folder & "\Programs Template Set.xlsx", 51: wb.Close False
    Set wb = xl.Workbooks.Add
    TsTab wb, "Read me", "This workbook is|Effort Standards;It belongs to|Kestrel;It starts from|Programs"
    TsTab wb, "Settings", "Setting|Value;body_size|13"
    wb.SaveAs e, 51: wb.Close False
    xl.Quit: Set xl = Nothing
    stage = "global"
    SKW_SetStandardsPath g
    s = "global: " & TsVals()
    k1 = SKW_StdKey()
    stage = "set"
    s = s & " ## choose: " & Replace(SKW_ChooseEffortStandards(e), vbCr, " / ") & " ## set: " & TsVals() & " key=" & (SKW_StdKey() <> k1) & " std=" & SKW_StdNote()
    stage = "first"
    TsStart e, "Global Standards"
    s = s & " ## first: " & TsVals() & " note=[" & SKW_EffortStdNote() & "]"
    TsStart e, "Efforts"
    s = s & " ## efforts: " & TsVals()
    stage = "gone"
    TsStart e, "Harbor Plans"
    s = s & " ## gone: " & TsVals() & " note=[" & SKW_EffortStdNote() & "]"
    stage = "arrives"
    FileCopy folder & "\Programs Template Set.xlsx", folder & "\Harbor Plans Template Set.xlsx"
    s = s & " ## arrives: " & TsVals()
    stage = "lines"
    ReDim v(1 To 3, 1 To 2)
    v(1, 1) = "This workbook is": v(1, 2) = "Program Standards"
    v(2, 1) = "It belongs to: Osprey": v(3, 1) = "It starts from: Programs"
    SKW_ReadMeLines v, kind, owner, starts
    s = s & " ## lines: " & kind & "/" & owner & "/" & starts
    SKW_ReadMeLines v, kind, owner
    s = s & " two: " & kind & "/" & owner
    SKW_SetStandardsPath prev
    SKW_SetEffortStdPath prevE
    TW_TemplateSet158 = s
    Exit Function
Bad:
    TW_TemplateSet158 = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    If Not xl Is Nothing Then xl.Quit
    SKW_SetStandardsPath prev
    SKW_SetEffortStdPath prevE
End Function

' A tab of a workbook from "cell|cell;cell|cell".
Private Sub TsTab(ByVal wb As Object, ByVal nm As String, ByVal cells As String)
    Dim ws As Object, r As Variant, c As Variant, i As Long, j As Long
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = nm
    For Each r In Split(cells, ";")
        i = i + 1
        j = 0
        For Each c In Split(r, "|")
            j = j + 1
            ws.Cells(i, j).Value = c
        Next
    Next
End Sub

' The effort's workbook now says it starts from another set.
Private Sub TsStart(ByVal p As String, ByVal setName As String)
    Dim xl As Object, wb As Object
    Set xl = CreateObject("Excel.Application")
    xl.DisplayAlerts = False
    Set wb = xl.Workbooks.Open(FileName:=p, UpdateLinks:=0, ReadOnly:=False, AddToMru:=False)
    wb.Worksheets("Read me").Range("B3").Value = setName
    wb.Save
    wb.Close False
    xl.Quit
    SKW_SetEffortStdPath p
End Sub

Private Function TsVals() As String
    Dim r As Object, s As String
    For Each r In SKW_WbRows("Settings")
        s = s & r("setting") & "=" & r("value") & ","
    Next
    TsVals = s & " captions=" & SKW_WbRows("Captions").Count & " phrases=" & SKW_WbRows("Phrases").Count & " field=" & SKW_WbRows("Fields")(1)("name")
End Function

' 1.60.0 to 1.65.0 (WM-1 to WM-6, item 266): the ten tools from his own macro list, one part at a time so that a stop in one
' does not hide the rest. Each: what it says it will change, what changed, and one Undo. Fictional Kestrel text.
Public Function TW_Wm165(ByVal part As String) As String
    Dim d As Object, n As Object, s As String, was As String, p As String, r As Object, i As Long, k As Long, t As Object
    SKW_Quiet = True
    SKW_ForgetEffort
    On Error GoTo Bad
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Text = "Approach" & vbCr & "The Kestrel crew  keeps its plan." & vbCr & vbCr & "One" & vbCr & "Two" & vbCr & "Staff" & vbCr & "Three" & vbCr & "Last words about kestrel."
    d.Paragraphs(1).Style = d.Styles(wdStyleHeading1)
    d.Paragraphs(6).Style = d.Styles(wdStyleHeading1)
    d.Range(0, 0).Select
    Select Case part
    Case "fonts"
        s = "open=" & SKW_FsOpen()
        Load frmSKWFontSpace
        s = s & " ## first: " & frmSKWFontSpace.TestState() & " ## brand: " & frmSKWFontSpace.TestBrand()
        was = d.Styles(wdStyleHeading1).Font.Name & "/" & d.Styles(wdStyleNormal).Font.Name
        frmSKWFontSpace.TestPress "all"
        s = s & " ## will: " & frmSKWFontSpace.TestPress("font:Courier New")
        s = s & " ## did: " & frmSKWFontSpace.TestPress("change") & " ## now=" & d.Styles(wdStyleHeading1).Font.Name & "/" & d.Styles(wdStyleNormal).Font.Name
        d.Undo 1
        s = s & " ## undone=" & (d.Styles(wdStyleHeading1).Font.Name & "/" & d.Styles(wdStyleNormal).Font.Name = was)
        Unload frmSKWFontSpace
        ' a style in a symbol font keeps it, and still takes the size
        Set r = d.Styles.Add("Kestrel Marks", wdStyleTypeParagraph)
        r.Font.Name = "Wingdings"
        r.Font.Size = 9
        d.Paragraphs(4).Style = r
        SKW_FsOpen
        Load frmSKWFontSpace
        frmSKWFontSpace.TestPress "row:Kestrel Marks"
        frmSKWFontSpace.TestPress "font:Courier New"
        frmSKWFontSpace.TestPress "size:14"
        s = s & " ## marks: " & frmSKWFontSpace.TestPress("change")
        s = s & " ## symbol=" & r.Font.Name & " " & r.Font.Size
        Unload frmSKWFontSpace
    Case "page"
        s = "open=" & SKW_PsOpen()
        Load frmSKWPageSet
        s = s & " ## first: " & frmSKWPageSet.TestState() & " ## brand: " & frmSKWPageSet.TestBrand()
        was = CStr(d.PageSetup.LeftMargin)
        frmSKWPageSet.TestPress "on:3"
        s = s & " ## will: " & frmSKWPageSet.TestPress("box:3=0.8")
        s = s & " ## did: " & frmSKWPageSet.TestPress("change")
        s = s & " ## now=" & Format$(d.PageSetup.LeftMargin, "0.0")
        d.Undo 1
        s = s & " ## undone=" & (CStr(d.PageSetup.LeftMargin) = was)
        d.Paragraphs(5).Range.Select
        s = s & " ## land: " & frmSKWPageSet.TestPress("land") & " ## turned="
        For i = 1 To d.Sections.Count
            s = s & d.Sections(i).PageSetup.Orientation
        Next
        d.Undo 1
        s = s & " ## back=" & d.Sections.Count
        Unload frmSKWPageSet
    Case "find"
        s = "open=" & SKW_FmOpen()
        Load frmSKWFindMark
        s = s & " ## brand: " & frmSKWFindMark.TestBrand()
        frmSKWFindMark.TestPress "text:kestrel"
        s = s & " ## found: " & frmSKWFindMark.TestPress("find")
        s = s & " ## mark: " & frmSKWFindMark.TestPress("mark")
        s = s & " ## lit=" & Lit165(d)
        d.Undo 1
        s = s & " ## undone=" & Lit165(d)
        was = d.Content.Text
        s = s & " ## select: " & frmSKWFindMark.TestPress("select")
        s = s & " ## text same=" & (d.Content.Text = was)
        Unload frmSKWFindMark
    Case "clean"
        was = d.Content.Text
        s = "open=" & SKW_CuOpen()
        Load frmSKWCleanUp
        s = s & " ## first: " & frmSKWCleanUp.TestState() & " ## brand: " & frmSKWCleanUp.TestBrand()
        frmSKWCleanUp.TestPress "copy"
        frmSKWCleanUp.TestPress "kind:3"
        s = s & " ## will: " & frmSKWCleanUp.TestPress("kind:5")
        s = s & " ## did: " & frmSKWCleanUp.TestPress("clean")
        s = s & " ## now=" & Replace(d.Content.Text, vbCr, "/")
        d.Undo 1
        s = s & " ## undone=" & (d.Content.Text = was)
        Unload frmSKWCleanUp
    Case "export"
        d.Comments.Add d.Paragraphs(2).Range, "Check this" & vbCr & "and that"
        d.Comments.Add d.Paragraphs(8).Range, "Reword"
        SKW_ExOpen
        Load frmSKWExport
        s = "first: " & frmSKWExport.TestState() & " ## brand: " & frmSKWExport.TestBrand()
        frmSKWExport.TestPress "to:1"
        k = Documents.Count
        s = s & " ## did: " & frmSKWExport.TestPress("export") & " ## docs=" & (Documents.Count - k)
        For Each n In Documents
            If n.FullName <> d.FullName And n.Tables.Count = 1 Then
                If InStr(n.Tables(1).Range.Text, "Reword") > 0 Then s = s & " ## table=" & n.Tables(1).Rows.Count & " rows, " & Replace(Replace(n.Tables(1).Range.Text, vbCr, "/"), Chr$(7), ""): n.Close SaveChanges:=0: Exit For
            End If
        Next
        Unload frmSKWExport
    Case "part"
        p = Environ$("TEMP") & "\Kestrel WM " & Format$(Now, "hhnnss")
        MkDir p
        d.SaveAs2 p & "\Kestrel.docx", 12
        was = d.Content.Text
        s = "open=" & SKW_SpOpen()
        Load frmSKWSavePart
        s = s & " ## brand: " & frmSKWSavePart.TestBrand() & " ## will: " & frmSKWSavePart.TestPress("heads")
        s = s & " ## did: " & frmSKWSavePart.TestPress("save") & " ## files="
        was = CStr(d.Content.Text = was)
        p = p & "\" & Dir165(p)
        i = 0
        Do While Len(DirAt165(p, i)) > 0
            Set n = Documents.Open(p & "\" & DirAt165(p, i), False, True, False)
            s = s & "[" & n.Name & ": " & Replace(n.Content.Text, vbCr, "/") & " " & n.Paragraphs(1).Style & "]"
            n.Close SaveChanges:=0
            i = i + 1
        Loop
        s = s & " ## same=" & was
        Unload frmSKWSavePart
    Case "list"
        d.Range(d.Paragraphs(4).Range.Start, d.Paragraphs(5).Range.End).ListFormat.ApplyListTemplate ListGalleries(2).ListTemplates(1), False
        d.Paragraphs(7).Range.ListFormat.ApplyListTemplate d.Paragraphs(4).Range.ListFormat.ListTemplate, True
        s = "open=" & SKW_LnOpen() & " ## was=" & Nums165(d)
        Load frmSKWListNum
        s = s & " ## brand: " & frmSKWListNum.TestBrand() & " ## will: " & frmSKWListNum.TestPress("heads")
        s = s & " ## did: " & frmSKWListNum.TestPress("restart")
        s = s & " ## now=" & Nums165(d)
        d.Undo 1
        s = s & " ## undone=" & Nums165(d)
        d.Range(d.Paragraphs(8).Range.Start + 5, d.Paragraphs(8).Range.Start + 5).Select
        s = s & " ## put: " & frmSKWListNum.TestPress("insert") & " ## fields=" & d.Fields.Count
        Unload frmSKWListNum
    Case "ref"
        Set r = d.Paragraphs(8).Range
        r.InsertParagraphAfter
        Set r = d.Paragraphs(9).Range
        r.InsertCaption Label:="Figure", Title:=" Kestrel bench"
        d.Paragraphs(2).Range.Select
        Selection.Collapse
        Selection.InsertCrossReference "Figure", wdOnlyLabelAndNumber, 1, True
        k = d.Fields.Count
        was = d.Paragraphs(2).Range.Fields(1).Result.Text
        s = "was=" & was & " ## will: " & SKW_NumberOnly("all", False) & " ## did: " & SKW_NumberOnly("all", True)
        s = s & " ## now=" & d.Paragraphs(2).Range.Fields(1).Result.Text
        d.Undo 1
        s = s & " ## undone=" & (d.Paragraphs(2).Range.Fields(1).Result.Text = was)
        SKW_NumberOnly "all", True
        d.Fields.Update
        s = s & " ## updated=" & d.Paragraphs(2).Range.Fields(1).Result.Text & " fields=" & (d.Fields.Count = k)
    Case "reports"
        Set r = d.Paragraphs(8).Range
        Set t = d.Tables.Add(r, 1, 2)
        t.AllowAutoFit = False
        t.Columns(1).Width = 400
        t.Columns(2).Width = 200
        t.Cell(1, 1).Range.Text = "A cell with more than ten letters"
        s = "margins: " & SKW_ContentPastMargins() & " / " & ReportText()
        CloseReport
        d.Activate
        d.Styles(wdStyleNormal).ParagraphFormat.WidowControl = False
        s = s & " ## widows: " & SKW_WidowCheck()
        CloseReport
        d.Activate
        SKW_CellLimit 10
        s = s & " ## cells: " & SKW_TableStandardsAudit() & " / " & ReportText()
        SKW_CellLimit 0
        CloseReport
    End Select
    d.Close SaveChanges:=0
    TW_Wm165 = part & ": " & s
    Exit Function
Bad:
    TW_Wm165 = part & ": " & s & " ## ERROR " & Err.Number & " " & Err.Description
    On Error Resume Next
    SKW_CellLimit 0
    Unload frmSKWFontSpace
    Unload frmSKWPageSet
    Unload frmSKWFindMark
    Unload frmSKWCleanUp
    Unload frmSKWExport
    Unload frmSKWSavePart
    Unload frmSKWListNum
    d.Close SaveChanges:=0
End Function

' 1.67.0 (RF-2): Insert Cross-reference, and the ranges Copy Review sends. Made-up Kestrel captions, Word's own numbering.
Public Function TW_Range167(ByVal part As String) As String
    Dim d As Object, s As String, r As Object, i As Long, was As String, fx As Object, pg As String, v As Variant, k As Long
    SKW_Quiet = True
    SKW_ForgetEffort
    On Error GoTo Bad
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Activate
    For Each v In Array("Crew hours", "Antenna sites", "Pass schedule", "Spares")
        Selection.InsertCaption Label:="Table", Title:=". " & v
        Selection.EndKey 5
        Selection.TypeParagraph
    Next
    Selection.Style = d.Styles(wdStyleNormal)
    Selection.TypeText "The hours are in Tables 1 to 4 for the Kestrel crew."
    Selection.TypeParagraph
    Selection.TypeText "Read  first."
    Selection.TypeParagraph
    Selection.TypeText "Appendix A: Resumes"
    Selection.Paragraphs(1).Style = d.Styles(wdStyleHeading1)
    Selection.TypeParagraph
    Selection.Style = d.Styles(wdStyleNormal)
    Selection.TypeText "See Appendix A for more."
    Select Case part
    Case "tool"
        d.Range(d.Paragraphs(6).Range.Start + 5, d.Paragraphs(6).Range.Start + 5).Select
        k = d.Fields.Count
        s = "open=" & SKW_RgOpen()
        Load frmSKWRefRange
        frmSKWRefRange.StartOn "insert"
        s = s & " ## brand: " & frmSKWRefRange.TestBrand() & " ## first: " & frmSKWRefRange.TestState()
        s = s & " ## ticked: " & frmSKWRefRange.TestPress("tick:0")
        frmSKWRefRange.TestPress "insert"
        s = s & " ## one=" & Line167(d, 6)
        d.Undo 1
        d.Range(d.Paragraphs(6).Range.Start + 5, d.Paragraphs(6).Range.Start + 5).Select
        frmSKWRefRange.TestPress "tick:1"
        s = s & " ## titled: " & frmSKWRefRange.TestPress("reads:2")
        frmSKWRefRange.TestPress "insert"
        s = s & " ## title=" & Line167(d, 6)
        d.Undo 1
        d.Range(d.Paragraphs(6).Range.Start + 5, d.Paragraphs(6).Range.Start + 5).Select
        frmSKWRefRange.TestPress "reads:0"
        frmSKWRefRange.TestPress "tick:0"
        s = s & " ## paged: " & frmSKWRefRange.TestPress("page")
        frmSKWRefRange.TestPress "insert"
        s = s & " ## page=" & Line167(d, 6)
        d.Undo 1
        d.Range(d.Paragraphs(6).Range.Start + 5, d.Paragraphs(6).Range.Start + 5).Select
        If InStr(frmSKWRefRange.TestState(), " on page ") = 0 Then s = s & " ## pageoff"
        frmSKWRefRange.TestPress "tick:0"
        frmSKWRefRange.TestPress "tick:3"
        s = s & " ## will: " & frmSKWRefRange.TestPress("range")
        s = s & " ## to: " & frmSKWRefRange.TestPress("join:1")
        frmSKWRefRange.TestPress "join:0"
        s = s & " ## did: " & frmSKWRefRange.TestPress("insert") & " ## now=" & Line167(d, 6)
        d.Undo 1
        s = s & " ## undone=" & Line167(d, 6) & " fields=" & (d.Fields.Count = k)
        frmSKWRefRange.TestPress "tick:0"
        frmSKWRefRange.TestPress "tick:1"
        frmSKWRefRange.TestPress "tick:3"
        frmSKWRefRange.TestPress "list"
        d.Range(d.Paragraphs(6).Range.Start + 5, d.Paragraphs(6).Range.Start + 5).Select
        frmSKWRefRange.TestPress "insert"
        s = s & " ## list=" & Line167(d, 6)
        d.Range(0, 0).Select
        Selection.InsertCaption Label:="Table", Title:=". New first"
        If d.Paragraphs(1).Range.Text Like "*Table 2*" Then d.Range(d.Paragraphs(1).Range.Start, d.Paragraphs(1).Range.Start).InsertParagraphBefore
        d.Fields.Update
        d.Fields.Update
        For i = 1 To d.Paragraphs.Count
            If d.Paragraphs(i).Range.Text Like "Read *" Then s = s & " ## after a new first table=" & Line167(d, i)
        Next
        Unload frmSKWRefRange
    Case "window"                                      ' 1.68.0 (XP-3): review, make live, point elsewhere, fix the sure ones
        was = d.Content.Text
        Load frmSKWRefRange
        frmSKWRefRange.StartOn "look"
        s = "first: " & frmSKWRefRange.TestState() & " ## same=" & (d.Content.Text = was)
        frmSKWRefRange.TestPress "all"
        frmSKWRefRange.TestPress "row:" & Row168("Tables 1 to 4")
        s = s & " ## live: " & frmSKWRefRange.TestPress("do") & " ## range=" & Line167(d, 5)
        d.Undo 1
        s = s & " ## undone=" & (d.Content.Text = was)
        frmSKWRefRange.TestPress "again"
        frmSKWRefRange.TestPress "all"
        frmSKWRefRange.TestPress "row:" & Row168("Tables 1 to 4")
        frmSKWRefRange.TestPress "do"
        d.Range(d.Paragraphs(6).Range.Start + 5, d.Paragraphs(6).Range.Start + 5).Select
        frmSKWRefRange.TestPress "openinsert"
        frmSKWRefRange.TestPress "tick:1"
        frmSKWRefRange.TestPress "insert"
        frmSKWRefRange.TestPress "back"
        frmSKWRefRange.TestPress "all"
        s = s & " ## row: " & frmSKWRefRange.TestPress("row:" & Row168("Table 2" & vbTab))
        s = s & " ## picking: " & frmSKWRefRange.TestPress("do")
        frmSKWRefRange.TestPress "to:2"
        s = s & " ## pointed: " & frmSKWRefRange.TestPress("point") & " ## one=" & Line167(d, 6)
        d.Range(0, 0).Select
        Selection.InsertCaption Label:="Table", Title:=". New first"
        If d.Paragraphs(1).Range.Text Like "*Table 2*" Then d.Range(d.Paragraphs(1).Range.Start, d.Paragraphs(1).Range.Start).InsertParagraphBefore
        s = s & " ## old: " & frmSKWRefRange.TestPress("again")
        s = s & " ## fixed: " & frmSKWRefRange.TestPress("fix")
        frmSKWRefRange.TestPress "all"
        frmSKWRefRange.TestPress "row:" & Row168("Appendix A" & vbTab)
        s = s & " ## app: " & frmSKWRefRange.TestPress("do") & " ## after="
        For i = 1 To d.Paragraphs.Count
            If d.Paragraphs(i).Range.Text Like "Read *" Or d.Paragraphs(i).Range.Text Like "The hours *" Or d.Paragraphs(i).Range.Text Like "See *" Then s = s & Line167(d, i)
        Next
        Unload frmSKWRefRange
    Case "fix", "half"
        If part = "half" Then
            Set r = d.Paragraphs(5).Range
            r.SetRange r.Start + 24, r.Start + 25              ' the 1 of Tables 1 to 4
            was = r.Text
            r.Delete
            d.Fields.Add d.Range(r.Start, r.Start), -1, "REF Kestrel1 \h", False
            Set r = d.Paragraphs(1).Range.Fields(1).Result
            d.Bookmarks.Add "Kestrel1", d.Range(r.Start, r.End)
            d.Fields.Update
            s = "took=" & was & " "
        End If
        Set fx = SKW_Json("{""key"": ""xref_range|1"", ""do"": ""range"", ""para"": 5, ""context"": ""The hours are in Tables 1 to 4 for the Kestrel crew."", ""shown"": ""Tables 1 to 4"", ""old"": """", " & _
            """typed"": ""Tables 1 to 4"", ""as"": ""number"", ""target"": null, ""parts"": [{""text"": ""Tables ""}, {""text"": ""1"", ""target"": {""kind"": ""caption"", ""label"": ""Table"", ""number"": ""1"", ""text"": ""Table 1. Crew hours"", ""bookmark"": """"}}, " & _
            "{""text"": "" through ""}, {""text"": ""4"", ""target"": {""kind"": ""caption"", ""label"": ""Table"", ""number"": ""4"", ""text"": ""Table 4. Spares"", ""bookmark"": """"}}]}")
        d.Bookmarks.ShowHidden = True
        d.TrackRevisions = True
        s = s & "waits=" & CStr(Not (SKW_XrWaits(d, fx) Is Nothing)) & " ## why=[" & SKW_XrOne(d, fx, pg) & "] ## done=" & (SKW_XrWaits(d, fx) Is Nothing)
        d.TrackRevisions = False
        d.Revisions.AcceptAll
        d.Fields.Update
        s = s & " ## now=" & Line167(d, 5) & " fields=" & d.Paragraphs(5).Range.Fields.Count
    Case "appendix"
        Set fx = SKW_Json("{""key"": ""xref_typed|1"", ""do"": ""link"", ""para"": 8, ""context"": ""See Appendix A for more."", ""shown"": ""Appendix A"", ""old"": """", ""typed"": ""Appendix A"", ""as"": ""number"", " & _
            """target"": {""kind"": ""heading"", ""label"": ""Appendix"", ""number"": ""A"", ""text"": ""Appendix A: Resumes"", ""bookmark"": """"}}")
        d.Bookmarks.ShowHidden = True
        d.TrackRevisions = True
        s = "why=[" & SKW_XrOne(d, fx, pg) & "]"
        d.TrackRevisions = False
        d.Revisions.AcceptAll
        d.Fields.Update
        s = s & " ## now=" & Line167(d, 8) & " fields=" & d.Paragraphs(8).Range.Fields.Count
    End Select
    d.Close SaveChanges:=0
    TW_Range167 = part & ": " & s
    Exit Function
Bad:
    TW_Range167 = part & ": " & s & " ## ERROR " & Err.Number & " " & Err.Description
    On Error Resume Next
    Unload frmSKWRefRange
    d.Close SaveChanges:=0
End Function

' Where a reference stands in the Cross-references window's list of all.
Private Function Row168(ByVal words As String) As Long
    Dim v As Variant, i As Long
    v = Split(SKW_RlRows(False), vbCr)
    For i = 0 To UBound(v)
        If InStr(v(i), words) > 0 Then Row168 = i: Exit Function
    Next
    Row168 = 0
End Function

' 1.67.0 (RF-4): Insert Field Code. The rows here: 1 page of volume, 2 heading, 3 caption by chapter, 4 count, 5 property.
Public Function TW_Field167(ByVal part As String) As String
    Dim d As Object, s As String, k As Long, was As String, n As Long
    SKW_Quiet = True
    SKW_ForgetEffort
    Set SKW_TestDesigns = SKW_Json(Fields167())
    On Error GoTo Bad
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Activate
    Selection.TypeText "Approach"
    Selection.Paragraphs(1).Style = d.Styles(wdStyleHeading1)
    Selection.Paragraphs(1).Range.ListFormat.ApplyListTemplate ListGalleries(3).ListTemplates(1)
    Selection.TypeParagraph
    Selection.Style = d.Styles(wdStyleNormal)
    Selection.Range.ListFormat.RemoveNumbers
    Selection.InsertCaption Label:="Table", Title:=". Crew hours"
    Selection.EndKey 5
    Selection.TypeParagraph
    Selection.Style = d.Styles(wdStyleNormal)
    Selection.TypeText "Read  first."
    n = d.Paragraphs.Count
    At167 d, n
    s = "open=" & SKW_FnOpen()
    Select Case part
    Case "window"
        Load frmSKWFieldNeed
        s = s & " ## brand: " & frmSKWFieldNeed.TestBrand() & " ## first: " & frmSKWFieldNeed.TestState()
        s = s & " ## did: " & frmSKWFieldNeed.TestPress("insert") & " ## now=" & Line167(d, n)
        d.Undo 1
        s = s & " ## undone=" & Line167(d, n)
        s = s & " ## heading: " & frmSKWFieldNeed.TestPress("need:1")
        Unload frmSKWFieldNeed
    Case "fields"
        s = s & " ## " & SKW_FnPut(4, "Requirement" & vbTab & "5") & " ## count=" & Line167(d, n)
        At167 d, n
        SKW_FnPut 4, "Requirement" & vbTab & "5"
        d.Fields.Update
        d.Fields.Update
        s = s & " next=" & Line167(d, n)
        d.Undo 1
        d.Paragraphs(n).Range.Text = "Read  first."
        At167 d, n
        s = s & " ## " & SKW_FnPut(3, "Exhibit" & vbTab & "Heading 1") & " ## chapter=" & Line167(d, n)
    Case "header"
        d.ActiveWindow.View.Type = wdPrintView
        d.ActiveWindow.View.SeekView = wdSeekCurrentPageHeader
        s = s & " ## " & SKW_FnPut(2, "Heading 1")
        d.ActiveWindow.View.SeekView = wdSeekMainDocument
        With d.Sections(1).Headers(wdHeaderFooterPrimary).Range
            s = s & " ## header=[" & Replace(.Text, vbCr, "") & "] fields=" & .Fields.Count
        End With
    Case "refuse"
        was = d.Content.Text
        k = d.Fields.Count
        s = s & " ## " & SKW_FnPut(2, "Glossary Term") & " ## " & SKW_FnPut(5, "Subject") & " ## same=" & (d.Content.Text = was And d.Fields.Count = k)
    End Select
    d.Close SaveChanges:=0
    Set SKW_TestDesigns = Nothing
    TW_Field167 = part & ": " & s
    Exit Function
Bad:
    TW_Field167 = part & ": " & s & " ## ERROR " & Err.Number & " " & Err.Description
    On Error Resume Next
    Unload frmSKWFieldNeed
    Set SKW_TestDesigns = Nothing
    d.Close SaveChanges:=0
End Function

' The cursor after "Read " in paragraph n.
Private Sub At167(ByVal d As Object, ByVal n As Long)
    d.Range(d.Paragraphs(n).Range.Start + 5, d.Paragraphs(n).Range.Start + 5).Select
End Sub

' The app's list (fieldneeds.for_word), a few rows as it writes them.
Private Function Fields167() As String
    Dim s As String
    s = s & "{""id"": ""page_of_volume"", ""name"": ""Page 3 of 12 for this volume"", ""where"": ""Page number"", ""text"": ""Page { PAGE } of { NUMPAGES }"", ""text_from"": """", ""no"
    s = s & "te"": ""The total counts every page in the file."", ""asks"": [], ""sample"": ""Page 3 of 12""}"
    s = s & ",{""id"": ""heading"", ""name"": ""The heading this page is in"", ""where"": ""Header or footer"", ""text"": ""{ STYLEREF <style> }"", ""text_from"": """", ""note"": ""In a "
    s = s & "header or footer it shows the first one on the page, or the last one before it."", ""asks"": [{""key"": ""style"", ""words"": ""Which heading or style?"", ""kind"""
    s = s & ": ""style"", ""value"": ""Heading 1"", ""options"": [""Heading 1"", ""Glossary Term""]}], ""sample"": ""Technical Approach""}"
    s = s & ",{""id"": ""caption_chapter"", ""name"": ""Table number by chapter"", ""where"": ""Caption"", ""text"": ""<label> { STYLEREF <level> \\s }-{ SEQ <label:id> \\* ARABI"
    s = s & "C \\s <level> }"", ""text_from"": """", ""note"": ""The count starts again after each heading of that level."", ""asks"": [{""key"": ""label"", ""words"": ""What is it "
    s = s & "a number for?"", ""kind"": ""label"", ""value"": ""Table"", ""options"": [""Table"", ""Figure"", ""Exhibit"", ""Equation""]}, {""key"": ""level"", ""words"": ""Which heading st"
    s = s & "arts a chapter?"", ""kind"": ""level"", ""value"": ""Heading 1"", ""options"": [""Heading 1"", ""Heading 2""]}], ""sample"": ""Table 2-2""}"
    s = s & ",{""id"": ""count"", ""name"": ""A number that counts up by itself"", ""where"": ""Other"", ""text"": ""<word> { SEQ <word:id> \\* ARABIC }"", ""text_from"": ""<word> { "
    s = s & "= <start-1> + { SEQ <word:id> } }"", ""note"": ""Each one you put in is one more than the one before it."", ""asks"": [{""key"": ""word"", ""words"": ""What word go"
    s = s & "es before it?"", ""kind"": ""word"", ""value"": ""Requirement"", ""options"": []}, {""key"": ""start"", ""words"": ""Which number does it start at?"", ""kind"": ""number"", "
    s = s & """value"": ""1"", ""options"": []}], ""sample"": ""Requirement 1""}"
    s = s & ",{""id"": ""property"", ""name"": ""A fact kept once for the whole file, such as its title"", ""where"": ""Header or footer"", ""text"": ""{ DOCPROPERTY \""<property>"
    s = s & "\"" }"", ""text_from"": """", ""note"": ""Change it once in the file's properties and it changes everywhere."", ""asks"": [{""key"": ""property"", ""words"": ""Which one"
    s = s & "?"", ""kind"": ""property"", ""value"": ""Title"", ""options"": [""Title"", ""Subject"", ""Company"", ""Author"", ""Manager"", ""Category"", ""Keywords""]}]"
    s = s & ", ""sample"": ""Volume I Technical""}"
    Fields167 = "{""schema_version"": ""1.0"", ""templates"": [], ""quick_parts"": [], ""table_designs"": [], ""captions"": [], ""page_numbers"": [], ""fields"": [" & s & "]}"
End Function

Private Function Line167(ByVal d As Object, ByVal n As Long) As String
    Line167 = "[" & Replace(d.Paragraphs(n).Range.Text, vbCr, "") & "]"
End Function

Private Function Lit165(ByVal d As Object) As String
    Dim w As Object
    For Each w In d.Words
        If w.HighlightColorIndex <> 0 Then Lit165 = Lit165 & "[" & Trim$(w.Text) & "]"
    Next
End Function

Private Function Nums165(ByVal d As Object) As String
    Dim p As Object
    For Each p In d.Paragraphs
        If p.Range.ListFormat.ListType <> 0 And p.OutlineLevel = 10 Then Nums165 = Nums165 & p.Range.ListFormat.ListValue
    Next
End Function

' The first folder inside p, and the n-th document (from 0) in a folder.
Private Function Dir165(ByVal p As String) As String
    Dim f As Object
    For Each f In CreateObject("Scripting.FileSystemObject").GetFolder(p).SubFolders
        Dir165 = f.Name: Exit Function
    Next
End Function

Private Function DirAt165(ByVal p As String, ByVal n As Long) As String
    Dim i As Long
    DirAt165 = Dir$(p & "\*.docx")
    For i = 1 To n
        DirAt165 = Dir$()
    Next
End Function

' Deck Layouts on the open test deck: the counts, slide 1 given slide 3's layout, the unused taken out, in a copy.
Public Function TW_Layouts165() As String
    Dim s As String, i As Long, v As Variant, to3 As Long, n As Long, c As Object
    SKW_Quiet = True
    On Error GoTo Bad
    s = "open=" & SKP_LyOpen() & " ## totals=" & SKP_LyTotals()
    n = SKP_TestDeck.Designs(1).SlideMaster.CustomLayouts.Count
    For Each v In Split(SKP_LyRows(), vbLf)
        i = i + 1
        If Split(v, "|")(1) = SKP_TestDeck.Slides(3).CustomLayout.Name Then to3 = i
    Next
    Load frmSKPLayouts
    s = s & " ## brand: " & frmSKPLayouts.TestBrand()
    frmSKPLayouts.TestPress "unused"
    frmSKPLayouts.TestPress "give:" & to3
    frmSKPLayouts.TestPress "which:2"
    s = s & " ## will: " & frmSKPLayouts.TestPress("nums:1")
    s = s & " ## did: " & frmSKPLayouts.TestPress("change")
    Unload frmSKPLayouts
    Set c = SKP_TestDeck.Application.Presentations.Open(SKP_LastCopy, -1, 0, 0)
    s = s & " ## copy=" & (c.Slides(1).CustomLayout.Name = c.Slides(3).CustomLayout.Name) & " fewer=" & (c.Designs(1).SlideMaster.CustomLayouts.Count < n)
    c.Close
    Kill SKP_LastCopy
    TW_Layouts165 = s & " ## same=" & (SKP_TestDeck.Designs(1).SlideMaster.CustomLayouts.Count = n And SKP_TestDeck.Slides(1).CustomLayout.Name <> SKP_TestDeck.Slides(3).CustomLayout.Name)
    Exit Function
Bad:
    TW_Layouts165 = s & " ## ERROR " & Err.Number & " " & Err.Description
    On Error Resume Next
    Unload frmSKPLayouts
End Function

' 1.66.0 (QP-4 to QP-6, item 269): Quick Parts, Fix This Table and Update Field Codes, on a template this test makes. Fictional Kestrel text.
Public Function TW_Parts166(ByVal part As String) As String
    Dim d As Object, n As Object, t As Object, s As String, p As String, was As String, i As Long, r As Object, c As Object
    SKW_Quiet = True
    On Error GoTo Bad
    p = Environ$("TEMP") & "\Kestrel QP " & part & Format$(Now, "hhnnss")
    MkDir p
    SKW_TestParts = Template166(p)
    Set SKW_TestDesigns = SKW_Json(Designs166())
    SKW_CapTestDir = p
    Set d = Documents.Add(Template:=SKW_TestParts)
    d.TrackRevisions = False
    s = "on=" & SKW_OnTemplate(d, was)               ' one step a line: VBA may read the right side of & first
    s = s & was
    d.Content.Text = "Approach" & vbCr & "Some words here." & vbCr & "Second words here." & vbCr & "Staff" & vbCr & "Last words."
    d.Paragraphs(1).Style = d.Styles(wdStyleHeading1)
    d.Paragraphs(4).Style = d.Styles(wdStyleHeading1)
    Select Case part
    Case "insert"
        was = d.Content.Text
        d.Range(d.Paragraphs(5).Range.Start, d.Paragraphs(5).Range.Start).Select
        Load frmSKWParts
        s = s & " ## brand: " & frmSKWParts.TestBrand() & " ## list: " & frmSKWParts.TestPress("find:callout")
        frmSKWParts.TestPress "pick:0"
        s = s & " ## did: " & frmSKWParts.TestPress("insert")
        s = s & " ## now=" & Replace(d.Content.Text, vbCr, "/") & " ## mark=" & Marks166(d)
        d.Undo 1
        s = s & " ## undone=" & (d.Content.Text = was)
    Case "save"
        d.Range(d.Paragraphs(2).Range.Start + 2, d.Paragraphs(3).Range.Start + 3).Select
        Load frmSKWParts
        frmSKWParts.TestPress "name:Key words"
        frmSKWParts.TestPress "cat:Callouts"
        s = s & " ## did: " & frmSKWParts.TestPress("save")
        Set n = Documents.Open(p & "\Quick Parts from Word\" & Dir$(p & "\Quick Parts from Word\*.docx"), False, True, False)
        s = s & " ## file=" & Replace(n.Content.Text, vbCr, "/")
        n.Close SaveChanges:=0
        s = s & " ## json=" & SKW_ReadUtf8(p & "\parts_word.json")
    Case "old"
        d.Bookmarks.Add "_SKP_55555555_00000000", d.Paragraphs(2).Range
        Set r = d.Sections(1).Headers(1).Range
        r.Text = "Old header"
        d.Bookmarks.Add "_SKP_11111111_00000000", d.Sections(1).Headers(1).Range
        was = d.Content.Text & d.Sections(1).Headers(1).Range.Text
        Load frmSKWParts
        s = s & " ## list: " & frmSKWParts.TestState()
        s = s & " ## did: " & frmSKWParts.TestPress("all")
        s = s & " ## now=" & Replace(d.Content.Text, vbCr, "/") & " ## header=" & Replace(d.Sections(1).Headers(1).Range.Text, vbCr, "/")
        s = s & " ## left=" & SKW_PartsOld(d, p, i).Count
        d.Undo 1
        s = s & " ## undone=" & (d.Content.Text & d.Sections(1).Headers(1).Range.Text = was)
        d.AttachedTemplate = ThisDocument.FullName
        s = s & " ## other: " & SKW_PartsUpdate(d, "_SKP_55555555_00000000")
        s = s & " ## same=" & (d.Content.Text & d.Sections(1).Headers(1).Range.Text = was)
    Case "table"
        Set t = d.Tables.Add(d.Paragraphs(5).Range, 3, 2)
        t.Cell(1, 1).Merge t.Cell(1, 2)
        t.Cell(1, 1).Range.Text = "Table 4. Crew hours by site and week"
        t.Cell(2, 1).Range.Text = "Task": t.Cell(2, 2).Range.Text = "Hours"
        t.Cell(3, 1).Range.Text = "Run" & vbCr & "Stand by": t.Cell(3, 2).Range.Text = "4"
        t.Range.Font.Name = "Courier New"
        t.Range.Font.Size = 14
        was = d.Content.Text
        t.Cell(3, 1).Range.Select
        Load frmSKWFixTable
        s = s & " ## brand: " & frmSKWFixTable.TestBrand() & " ## first: " & frmSKWFixTable.TestState()
        s = s & " ## picture: " & frmSKWFixTable.TestPicture()
        s = s & " ## did: " & frmSKWFixTable.TestPress("fix") & " ## styles="
        For Each c In t.Range.Cells                  ' the table's own paragraphs also count Word's mark at the end of each row
            For Each r In c.Range.Paragraphs
                s = s & IIf(i > 0, ",", "") & r.Style: i = i + 1
            Next
        Next
        s = s & " ## share=" & Round(100 * t.Cell(2, 1).Width / (t.Cell(2, 1).Width + t.Cell(2, 2).Width)) & " align=" & t.Cell(3, 2).Range.Paragraphs(1).Alignment
        s = s & " ## font=" & (t.Cell(3, 1).Range.Font.Name = d.Styles("Table Text").Font.Name) & " bold=" & t.Cell(2, 1).Range.Font.Bold
        s = s & " ## words=" & (InStr(t.Range.Text, "Crew hours by site and week") > 0 And InStr(t.Range.Text, "Stand by") > 0 And t.Range.Cells.Count = 5)
        s = s & " ## fields=" & t.Range.Fields.Count & " ## mark=" & UBound(Split(Marks166(d), "_SKP_"))
        d.Undo 1
        s = s & " ## undone=" & (d.Content.Text = was)
        Unload frmSKWFixTable
    Case "numbers"
        d.Paragraphs(2).Range.Text = "Table 9. Crew hours by site and week" & vbCr
        d.Paragraphs(2).Style = d.Styles(wdStyleCaption)
        d.Paragraphs(5).Range.Text = "Table 9. Staff on hand by site and week"
        d.Paragraphs(5).Style = d.Styles(wdStyleCaption)
        was = d.Content.Text
        s = s & " ## did: " & SKW_FixNumbers()
        s = s & " ## caps=" & Caps166(d)
        d.Activate
        d.Undo 1
        s = s & " ## undone=" & (d.Content.Text = was)
        SKW_FixNumbers
        d.Activate
        d.Range(0, 0).InsertBefore "Summary" & vbCr
        s = s & " ## again: " & SKW_FixNumbers()
        s = s & " ## moved=" & Caps166(d) & " ##"
    Case "footer"                                      ' 1.68.0 (XP-4): a section number put in the footer by hand
        Set SKW_TestDesigns = SKW_Json(Replace(Designs166(), Q168("'page_numbers':[]"), Q168("'page_numbers':[{'part':'Body','starts':'first','format':'decimal','restart':'each','start_at':1,'chapter_level':1,'chapter_style':'" & d.Styles(wdStyleHeading1).NameLocal & "','separator':'hyphen','styles':[]}]")))
        d.Range(d.Paragraphs(4).Range.Start, d.Paragraphs(4).Range.Start).InsertBreak 2
        d.Paragraphs(2).Range.InsertParagraphBefore
        d.Paragraphs(2).Style = d.Styles(wdStyleNormal)
        d.TablesOfContents.Add d.Range(d.Paragraphs(2).Range.Start, d.Paragraphs(2).Range.Start), True, 1, 1
        Set r = d.Sections(1).Footers(wdHeaderFooterPrimary).Range
        r.Text = "Kestrel "
        Set r = d.Sections(1).Footers(wdHeaderFooterPrimary).Range
        r.SetRange r.End - 1, r.End - 1
        d.Fields.Add r, -1, "STYLEREF 1 \s", False
        Set r = d.Sections(1).Footers(wdHeaderFooterPrimary).Range
        r.InsertAfter "-"
        Set r = d.Sections(1).Footers(wdHeaderFooterPrimary).Range
        r.SetRange r.End - 1, r.End - 1
        d.Fields.Add r, -1, "PAGE", False
        s = s & " ## before=" & Replace(d.Sections(1).Footers(wdHeaderFooterPrimary).Range.Text, vbCr, "") & " toc=" & Toc168(d)
        s = s & " ## did: " & SKW_FixNumbers()
        If Not SKW_LastReport Is Nothing Then s = s & " ## said=" & Replace(SKW_LastReport.Content.Text, vbCr, " "): SKW_LastReport.Close SaveChanges:=0
        d.Activate
        For i = 1 To d.Sections.Count
            s = s & " ## foot" & i & "=" & Replace(d.Sections(i).Footers(wdHeaderFooterPrimary).Range.Text, vbCr, "") & " fields=" & d.Sections(i).Footers(wdHeaderFooterPrimary).Range.Fields.Count & _
                " by=" & d.Sections(i).Headers(wdHeaderFooterPrimary).PageNumbers.IncludeChapterNumber
        Next
        s = s & " ## toc=" & Toc168(d) & " ## again: " & SKW_FixNumbers() & " ##"
        If Not SKW_LastReport Is Nothing Then SKW_LastReport.Close SaveChanges:=0
        d.Activate
    Case "choose"                                      ' 1.68.0 (call l): the list as a window, and Choose Now
        d.Paragraphs(5).Range.InsertBefore "See "
        Set r = d.Range(d.Paragraphs(5).Range.Start + 4, d.Paragraphs(5).Range.Start + 4)
        d.Fields.Add r, -1, "REF _Ref999999 \h", False
        d.Paragraphs(2).Range.Text = "Table 9. Crew hours by site and week" & vbCr
        d.Paragraphs(2).Style = d.Styles(wdStyleCaption)
        SKW_Quiet = False
        SKW_NumbersShown
        s = s & " ## brand: " & frmSKWNumbers.TestBrand() & " ## list: " & frmSKWNumbers.TestState()
        s = s & " ## why=[" & SKW_NmChoose() & "] ## opened: " & frmSKWRefRange.TestState()
        frmSKWRefRange.TestPress "do"
        frmSKWRefRange.TestPress "to:0"
        s = s & " ## put: " & frmSKWRefRange.TestPress("point") & " ## now=" & Line167(d, 5)
        Unload frmSKWRefRange
        Unload frmSKWNumbers
        SKW_Quiet = True
    Case "sections"                                    ' 1.69.0 (HT-4): a section's hidden tag that was lost
        was = Replace("{'schema_version':'1.0','templates':['Kestrel Volume I'],'quick_parts':[],'table_designs':[],'captions':[],'page_numbers':[]," & _
            "'sections':[{'id':'H00000001','words':'Approach','number':'1','volume':'Volume I'},{'id':'H00000002','words':'Staff','number':'2','volume':'Volume I'}]}", "'", Chr$(34))
        Set SKW_TestDesigns = SKW_Json(was)
        d.CustomDocumentProperties.Add "StationkeeperSetupPart", False, 4, "Volume I"
        d.Bookmarks.Add "_SKH0000FFFF", d.Range(d.Paragraphs(2).Range.Start, d.Paragraphs(2).Range.End - 1)
        s = s & " ## first: " & Sections169(d)
        d.Paragraphs(4).Range.Delete
        d.Paragraphs(4).Range.InsertBefore "Staff" & vbCr
        d.Paragraphs(4).Style = d.Styles(wdStyleHeading1)
        s = s & " ## lost: " & Marks169(d)
        s = s & " ## back: " & Sections169(d)
        d.Undo 1
        s = s & " ## undone: " & Marks169(d)
        s = s & " ## again: " & Sections169(d)
        d.Range(d.Paragraphs(1).Range.Start + 2, d.Paragraphs(1).Range.Start + 2).InsertAfter "xyz"
        s = s & " ## reworded: " & Sections169(d)
        d.Paragraphs(4).Range.Delete
        d.Paragraphs(4).Range.InsertBefore "Crew" & vbCr
        d.Paragraphs(4).Style = d.Styles(wdStyleHeading1)
        s = s & " ## guess: " & Sections169(d)
        s = s & " ## vars=" & Replace(Replace(d.Variables("SK Sections").Value, ChrW(182), "/"), ChrW(166), "=") & " ##"
        d.Range(d.Paragraphs(1).Range.Start, d.Paragraphs(1).Range.Start).Select   ' Enter at a tagged heading's start, and a new heading typed there
        Selection.TypeParagraph
        d.Range(d.Paragraphs(1).Range.Start, d.Paragraphs(1).Range.Start).Select
        Selection.TypeText "Overview"
        s = s & " stretched: " & Marks169(d)
        s = s & " ## front: " & Sections169(d) & " ##"
        d.Range(d.Paragraphs(2).Range.Start, d.Paragraphs(2).Range.End - 1).Text = "Retiring Surprises"      ' 1.69.1: reworded, and then a new heading typed in front
        d.Range(d.Paragraphs(2).Range.Start, d.Paragraphs(2).Range.Start).Select
        Selection.TypeParagraph
        d.Range(d.Paragraphs(2).Range.Start, d.Paragraphs(2).Range.Start).Select
        Selection.TypeText "New Heading"
        s = s & " ## unsure: " & Sections169(d) & " ##"
        s = s & " ## kept=" & Replace(Replace(d.Variables("SK Sections").Value, ChrW(182), "/"), ChrW(166), "=") & " ##"
    Case "memory"                                      ' 1.67.0 (RF-3)
        d.Paragraphs(2).Range.Text = "Table 9. Crew hours by site and week" & vbCr
        d.Paragraphs(2).Style = d.Styles(wdStyleCaption)
        Fix167 d
        Set r = d.Paragraphs(d.Paragraphs.Count).Range
        r.InsertBefore "Last words. See "
        r.SetRange r.Start + 16, d.Content.End - 1
        If r.End > r.Start Then r.Delete
        r.InsertCrossReference "Table", 3, 1, False, False          ' wdOnlyLabelAndNumber
        Fix167 d
        d.Bookmarks.ShowHidden = True
        was = Refs167(d)
        s = s & " ## ref=" & Line167(d, d.Paragraphs.Count) & " ## vars=" & d.Variables.Count & " names=" & was
        d.Range(d.Paragraphs(2).Range.Start, d.Paragraphs(2).Range.Start).Select
        Selection.TypeParagraph
        Fix167 d
        s = s & " ## pulled=" & Line167(d, d.Paragraphs.Count)
        d.Paragraphs(3).Range.Delete
        Retype167 d, "Table 4. Crew hours by site and week"
        i = InStr(d.Content.Text, "Table 4.")
        s = s & " ## did: " & SKW_FixNumbers()
        If Not SKW_LastReport Is Nothing Then SKW_LastReport.Close SaveChanges:=0
        d.Activate
        d.Bookmarks.ShowHidden = True
        s = s & " ## now=" & Line167(d, d.Paragraphs.Count) & " same=" & (Refs167(d) = was)
        d.Undo 1
        s = s & " ## undone=" & (i > 0 And InStr(d.Content.Text, "Table 4.") = i)
        For i = d.Paragraphs.Count To 1 Step -1
            If d.Paragraphs(i).Range.Text Like "Table 4.*" Then d.Paragraphs(i).Range.Delete: Exit For
        Next
        Retype167 d, "Table 4. Crew hours by site"
        SKW_FixNumbers
        s = s & " ## said=" & Replace(SKW_LastReport.Content.Text, vbCr, " ")
        SKW_LastReport.Close SaveChanges:=0
        d.Activate
        s = s & " ## guess=" & Line167(d, d.Paragraphs.Count) & " ##"
    End Select
    Tidy166 d
    TW_Parts166 = part & ": " & s
    Exit Function
Bad:
    s = s & " ## ERROR " & Err.Number & " " & Err.Description
    Tidy166 d
    TW_Parts166 = part & ": " & s
End Function

' Update Field Codes with its report closed again.
Private Sub Fix167(ByVal d As Object)
    d.Activate
    SKW_FixNumbers
    If Not SKW_LastReport Is Nothing Then SKW_LastReport.Close SaveChanges:=0
    d.Activate
End Sub

' A typed caption under the heading Staff.
Private Sub Retype167(ByVal d As Object, ByVal words As String)
    Dim i As Long
    For i = 1 To d.Paragraphs.Count
        If d.Paragraphs(i).Range.Text = "Staff" & vbCr Then Exit For
    Next
    d.Paragraphs(i + 1).Range.InsertBefore words & vbCr
    d.Paragraphs(i + 1).Style = d.Styles(wdStyleCaption)
End Sub

Private Function Q168(ByVal t As String) As String
    Q168 = Replace(t, "'", Chr$(34))
End Function

' The table of contents, a line each, its page after a colon.
Private Function Toc168(ByVal d As Object) As String
    d.TablesOfContents(1).Update
    Toc168 = "[" & Replace(Replace(d.TablesOfContents(1).Range.Text, vbTab, ":"), vbCr, "/") & "]"
End Function

' The names of the hidden cross-reference bookmarks.
Private Function Refs167(ByVal d As Object) As String
    Dim b As Object
    For Each b In d.Bookmarks
        If LCase$(Left$(b.Name, 4)) = "_ref" Then Refs167 = Refs167 & b.Name & " "
    Next
End Function

Private Sub Tidy166(ByVal d As Object)
    On Error Resume Next
    Unload frmSKWParts
    Unload frmSKWFixTable
    Unload frmSKWNumbers
    Unload frmSKWRefRange
    SKW_Quiet = True
    Set SKW_TestDesigns = Nothing
    SKW_TestParts = ""
    SKW_CapTestDir = ""
    d.Close SaveChanges:=0
End Sub

Private Function Caps166(ByVal d As Object) As String
    Dim p As Object
    For Each p In d.Paragraphs
        If p.Style = d.Styles(wdStyleCaption).NameLocal Then Caps166 = Caps166 & "[" & Replace(Replace(p.Range.Text, vbCr, ""), vbTab, " ") & "]"
    Next
End Function

Private Function Marks166(ByVal d As Object) As String
    Dim b As Object
    d.Bookmarks.ShowHidden = True
    For Each b In d.Bookmarks
        If Left$(b.Name, 5) = "_SKP_" Then Marks166 = Marks166 & b.Name
    Next
    d.Bookmarks.ShowHidden = False
End Function

' The effort's template as the app makes it: its name kept in the file, its styles, and two Quick Parts that say which they are.
Private Function Template166(ByVal folder As String) As String
    Dim x As Object, t As Object, tt As Object, v As Variant
    Set x = Documents.Add(NewTemplate:=True)
    x.CustomDocumentProperties.Add "SK Template", False, 4, "Kestrel Volume I"
    For Each v In Array("Table Header", "Table Text")
        x.Styles.Add(CStr(v), 1).BaseStyle = x.Styles(wdStyleNormal).NameLocal
    Next
    With x.ListTemplates.Add(True).ListLevels(1)
        .NumberFormat = "%1"
        .NumberStyle = 0
        .LinkedStyle = x.Styles(wdStyleHeading1).NameLocal
    End With
    x.SaveAs2 folder & "\Kestrel Volume I.dotx", 14
    x.Content.Text = "New callout" & vbCr & "New header" & vbCr
    x.Bookmarks.Add "_SKP_55555555_66666666", x.Paragraphs(1).Range
    For Each t In Templates
        If LCase$(t.FullName) = LCase$(x.FullName) Then Set tt = t
    Next
    If tt Is Nothing Then Set tt = x.AttachedTemplate
    tt.BuildingBlockEntries.Add "Kestrel Callout", 1, "Callouts", x.Paragraphs(1).Range
    tt.BuildingBlockEntries.Add "Kestrel Header", 1, "Headers", x.Paragraphs(2).Range
    x.Content.Delete
    x.Save
    Template166 = x.FullName
    x.Close SaveChanges:=0
End Function

' 1.69.0 (HT-4): Update Field Codes, what it said, and where the sections' tags are.
Private Function Sections169(ByVal d As Object) As String
    Sections169 = Replace(SKW_FixNumbers(), vbCr, " ")
    If Not SKW_LastReport Is Nothing Then
        Sections169 = Sections169 & " | listed: " & Replace(SKW_LastReport.Content.Text, vbCr, " ")
        SKW_LastReport.Close SaveChanges:=0
    End If
    d.Activate
    Sections169 = Sections169 & " | " & Marks169(d)
End Function

Private Function Marks169(ByVal d As Object) As String
    Dim b As Object, was As Boolean
    was = d.Bookmarks.ShowHidden
    d.Bookmarks.ShowHidden = True
    For Each b In d.Bookmarks
        If b.Name Like "_SKH*" Then Marks169 = Marks169 & "[" & b.Name & "=" & Replace(b.Range.Text, vbCr, "/") & "]"
    Next
    d.Bookmarks.ShowHidden = was
End Function

Private Function Designs166() As String
    Dim s As String, cell As String
    cell = "'align':0,'valign':1,'top':'0','bottom':'0','left':'0','right':'0','span':"
    s = "{'schema_version':'1.0','templates':['Kestrel Volume I'],'quick_parts':[" & _
        "{'name':'Kestrel Callout','was':'','category':'Callouts','gallery':'','kind':'Text','part':'55555555','look':'66666666','words':'New callout'}," & _
        "{'name':'Kestrel Header','was':'','category':'Headers','gallery':'','kind':'Header','part':'11111111','look':'22222222','words':'New header'}]," & _
        "'table_designs':[{'name':'Hours table','was':'','part':'a1a1a1a1','look':'b2b2b2b2','columns':2,'widths':[60,40],'width':'100%','align':0,'indent':0,'foot':['1|8|1F3864','1|8|1F3864'],'margins':{'top':0,'left':4,'bottom':0,'right':4},'rows':["
    s = s & "{'role':'caption','height':0,'exact':false,'keep':true,'repeat':true,'cells':[{" & cell & "2,'style':'Caption','fill':'1F3864','color':'FFFFFF'}]}," & _
        "{'role':'header','height':0,'exact':false,'keep':true,'repeat':true,'cells':[{" & cell & "1,'style':'Table Header','fill':'D9E2F3','bold':true},{" & cell & "1,'style':'Table Header','fill':'D9E2F3','bold':true}]}," & _
        "{'role':'body','height':0,'exact':false,'keep':true,'repeat':false,'cells':[{" & cell & "1,'style':'Table Text','fill':''},{" & Replace(cell, "'align':0", "'align':1") & "1,'style':'Table Text','fill':''}]}]}],"
    s = s & "'captions':[{'label':'Table','count':'Table','part':'body','chapter_level':1,'chapter_field':'STYLEREF 1 ~~s','number_field':'SEQ Table ~~* ARABIC ~~s 1','separator':'-','after':'.~t','style':'Caption','position':'above'}],'page_numbers':[]}"
    Designs166 = Replace(Replace(s, "'", Chr$(34)), "~", "\")
End Function

' ---------------------------------------------------------------------
' 1.71.0: the second batch of faults the pressure test found (E28 to E30)
' ---------------------------------------------------------------------
Public Function TW_Faults171(ByVal part As String) As String
    Dim d As Object, s As String, t As Object, lt As Object, r As Object, rd As Object, v As Variant
    SKW_Quiet = True
    SKW_ForgetEffort
    On Error GoTo Bad
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Delete
    d.Activate
    Select Case part
    Case "words"
        For Each v In Array("Table 1 - Kestrel parts|Normal", "Figure 3: New bracket|Normal", "Table 2-1" & vbTab & "Kestrel crews|Normal", "Table 4 Crew hours|Caption", _
                            "Table 1 lists the parts.|Normal", "Table 1 - Kestrel parts" & vbTab & "7|TOC 1", "Tables 1 - 4 list them.|Normal")
            s = s & "[" & SKW_TypedCaption(Split(v, "|")(0), Split(v, "|")(1)) & "]"
        Next
        s = s & " ## heads="
        For Each v In Array("4.1.1 Test", "2. Crews", "3" & vbTab & "Hours", "2026 plan", "3 crews at work", "Overview", "2.5 hours of work", "2.5 Hours")
            s = s & "[" & SKW_TypedHeadingNumber(CStr(v)) & "]"
        Next
        s = s & " ## marks=[" & SKW_TypedMarker("o" & vbTab & "second level") & "][" & SKW_TypedMarker("o second level") & "][" & SKW_TypedMarker("o Second level") & "]"
        s = s & " ## files=" & SKP_IsFileName("DM1-T-007_v3.png") & SKP_IsFileName("Kestrel on the pad") & SKP_IsFileName("The crew reads plan.pdf.")
    Case "captions"
        AddPara d, "Table 1 - Kestrel parts"
        Set t = d.Tables.Add(AtEnd(d), 2, 2)
        t.Cell(1, 1).Range.Text = "Part": t.Cell(2, 1).Range.Text = "Bracket"
        d.Content.InsertParagraphAfter
        AddPara d, "Table 1 lists the parts."
        s = SKW_CaptionAudit() & " ## " & ReportText()
        CloseReport
    Case "lists"
        AddPara d, "4.1.1 Kestrel test", "Heading 2"
        AddPara d, "o" & vbTab & "second level"
        s = SKW_TypedListsFinder() & " ## " & ReportText()
        CloseReport
    Case "total"
        Set t = d.Tables.Add(AtEnd(d), 4, 3)
        FillRow3 t, 1, "Item", "Hours", "Cost"
        FillRow3 t, 2, "Engineer", "120", "$1,200"
        FillRow3 t, 3, "Technician", "80", "$900"
        FillRow3 t, 4, "Total", "200", "$2,100"
        t.Cell(4, 1).Range.Text = vbCr & "Total" & vbCr
        t.Range.ParagraphFormat.Alignment = 2
        t.Cell(3, 2).Range.ParagraphFormat.Alignment = 0
        s = SKW_TableRolesCheck() & " ## " & ReportText()
        CloseReport
    Case "refs"
        Set lt = d.ListTemplates.Add(True)
        lt.ListLevels(1).NumberFormat = "%1"
        lt.ListLevels(1).NumberStyle = 0
        lt.ListLevels(1).LinkedStyle = d.Styles(-2).NameLocal
        AddPara d, "Overview", "Heading 1"
        AddPara d, "See section 1.4 for the crews."
        AddPara d, "The offeror shall meet section 1.4 as written."
        AddPara d, "See section 7.4 for the crews."
        AddPara d, "See section 1.4 of the Statement of Work."
        s = "read=[" & SKW_RlRead() & "]"                       ' read first: in one line VBA asks for the rows before the list is read
        s = s & " ## rows=" & Replace(Replace(SKW_RlRows(False), vbTab, "|"), vbCr, " / ")
    Case "tracked"
        AddPara d, "The crew met  at noon."
        AddPara d, "The plan holds  for nine days."
        AddPara d, "One space here."
        d.TrackRevisions = True
        Set r = FindText(d, "plan")
        r.InsertBefore "first "
        Set r = FindText(d, "One")
        r.Delete
        d.TrackRevisions = False
        s = "revisions=" & d.Revisions.Count & " ## " & SKW_TypographySweep() & " ## " & ReportText()
        CloseReport
    End Select
    d.Close SaveChanges:=0
    TW_Faults171 = part & ": " & s
    Exit Function
Bad:
    TW_Faults171 = part & ": " & s & " ## ERROR " & Err.Number & " " & Err.Description
    On Error Resume Next
    CloseReport
    d.Close SaveChanges:=0
End Function

' Every design's heading and body font.
Private Sub ThemeTo(ByVal p As Object, ByVal nm As String)
    Dim d As Object
    For Each d In p.Designs
        d.SlideMaster.Theme.ThemeFontScheme.MajorFont(1).Name = nm
        d.SlideMaster.Theme.ThemeFontScheme.MinorFont(1).Name = nm
    Next
End Sub

Private Function PlacesOf(ByVal c As Collection) As String
    Dim r As Variant
    For Each r In c
        PlacesOf = PlacesOf & "[" & r(0) & "/" & r(1) & "/" & r(2) & "/" & r(3) & "/" & r(4) & "]"
    Next
End Function

' The speaker notes' own theme: a master of its own.
Private Sub NotesThemeTo(ByVal p As Object, ByVal nm As String)
    p.NotesMaster.Theme.ThemeFontScheme.MajorFont(1).Name = nm
    p.NotesMaster.Theme.ThemeFontScheme.MinorFont(1).Name = nm
End Sub

' 1.73.0 (E39): a deck whose theme font is not on the list, then the same deck with one that is, its speaker notes' theme first not
' on the list (Verdana), then on it. arg: a folder | the standards workbook
' (its Fonts allowed tab has Arial). The box on slide 1 is in Comic Sans MS, the title in the theme's font.
Public Function TW_ThemeFont173(ByVal arg As String) As String
    Dim p As Object, c As Object, s As String, tb As Object, was As Object, prev As String, prevE As String, folder As String, why As String, v As Variant, path As String
    SKW_Quiet = True
    folder = Split(arg, "|")(0)
    prev = SKW_StandardsPath(): prevE = SKW_EffortStdPath()
    Set was = SKP_TestDeck
    On Error GoTo Bad
    SKW_SetEffortStdPath ""
    SKW_SetStandardsPath CStr(Split(arg, "|")(1))
    Set mPP = CreateObject("PowerPoint.Application")
    mPPMine = (mPP.Presentations.Count = 0)
    Set p = mPP.Presentations.Add(0)
    p.Slides.Add 1, 11
    p.Slides(1).Shapes(1).TextFrame.TextRange.Text = "Kestrel crews"
    Set tb = p.Slides(1).Shapes.AddTextbox(1, 72, 200, 400, 60)
    tb.Name = "Words"
    tb.TextFrame.TextRange.Text = "The crew meets at noon."
    tb.TextFrame.TextRange.Font.Name = "Comic Sans MS"
    Set SKP_TestDeck = p
    p.Slides(1).NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text = "Say who attends."
    For Each v In Array("Courier New", "Arial", "Arial notes")
        ThemeTo p, Replace(v, " notes", "")
        NotesThemeTo p, IIf(InStr(v, "notes") > 0, "Arial", "Verdana")
        path = folder & "\Theme font " & v & ".pptx"
        p.SaveAs path
        s = s & " ## " & v & ": audit=" & SKP_DeckFontAudit() & " fixable=" & (SKW_Fixable > 0)
        CloseReport
        s = s & " places=" & PlacesOf(SKP_TmRead(p, "deck:fonts", why))
        path = folder & "\Theme font " & v & " fixed.pptx"
        s = s & " fix=" & Replace(SKP_DeckFontFix(path), vbCr, " / ")
        CloseReport
        If Len(Dir$(path)) = 0 Then
            s = s & " copy=none"
        Else
            Set c = mPP.Presentations.Open(path, -1, 0, 0)
            s = s & " copy=" & c.Slides(1).Shapes("Words").TextFrame.TextRange.Font.Name
            c.Close
        End If
        s = s & " deck=" & p.Slides(1).Shapes("Words").TextFrame.TextRange.Font.Name
    Next
    GoTo Tidy
Bad:
    s = s & " ## ERROR " & Err.Number & " " & Err.Description
    Resume Tidy
Tidy:
    On Error Resume Next
    CloseReport
    SKW_SetStandardsPath prev
    SKW_SetEffortStdPath prevE
    p.Saved = -1
    p.Close
    Set SKP_TestDeck = was
    If mPPMine Then mPP.Quit
    TW_ThemeFont173 = s
End Function

' 1.73.0: Caption Numbering Check and its fix on captions typed in Normal. arg: a folder | the standards workbook (a Captions sheet).
Public Function TW_Typed173(ByVal arg As String) As String
    Dim d As Object, c As Object, s As String, prev As String, folder As String
    SKW_Quiet = True
    folder = Split(arg, "|")(0)
    prev = SKW_StandardsPath()
    On Error GoTo Bad
    SKW_SetStandardsPath CStr(Split(arg, "|")(1))
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Delete
    d.Activate
    AddPara d, "Kestrel ground segment", "Heading 1"
    AddPara d, "Table 1 - Kestrel parts", "Normal"
    AddPara d, "Table 1 lists the parts.", "Normal"
    AddPara d, "Figure 3: New bracket", "Normal"
    AddPara d, "The crew sees Figure 3 at noon.", "Normal"
    d.SaveAs2 FileName:=folder & "\Typed captions 1.73.docx", FileFormat:=12
    s = "check: " & SKW_CaptionNumberCheck() & " fixable=" & SKW_Fixable & " saved=" & d.Saved
    CloseReport
    d.Activate
    s = s & " ## fix: " & Replace(SKW_CaptionNumberFixCopy(folder & "\Typed captions 1.73 fixed.docx"), vbCr, " / ")
    Set c = ActiveDocument
    c.ActiveWindow.View.ShowFieldCodes = False
    s = s & " ## T=" & CapState(c, "Kestrel parts") & " ## F=" & CapState(c, "New bracket") & " ## L=" & CapState(c, "lists the parts") & _
        " ## style=" & ParaStyleOf(FindText(c, "Kestrel parts").Paragraphs(1)) & " ## source=" & CapState(d, "Kestrel parts")
    If c.FullName <> d.FullName Then c.Close SaveChanges:=0
    GoTo Tidy
Bad:
    s = s & " ## ERROR " & Err.Number & " " & Err.Description
    Resume Tidy
Tidy:
    On Error Resume Next
    CloseReport
    SKW_SetStandardsPath prev
    d.Close SaveChanges:=0
    TW_Typed173 = s
End Function

Private Sub FillRow3(ByVal t As Object, ByVal r As Long, ByVal a As String, ByVal b As String, ByVal c As String)
    t.Cell(r, 1).Range.Text = a: t.Cell(r, 2).Range.Text = b: t.Cell(r, 3).Range.Text = c
End Sub

' A deck of three slides: two text boxes over each other, a picture whose alt text is its file's name; the limit is two slides.
' arg: where the deck is saved | the standards workbook (a limit is put on it in memory only).
Public Function TW_Deck171(ByVal arg As String) As String
    Dim p As Object, s As Object, tb As Object, out As String, was As Object, c As Collection, e As Object, i As Long, path As String, prev As String
    SKW_Quiet = True
    path = Split(arg, "|")(0)
    prev = SKW_StandardsPath()
    SKW_SetStandardsPath CStr(Split(arg, "|")(1))
    Set was = SKP_TestDeck
    On Error GoTo Bad
    Set mPP = CreateObject("PowerPoint.Application")
    mPPMine = (mPP.Presentations.Count = 0)
    Set p = mPP.Presentations.Add(0)
    For i = 1 To 3
        p.Slides.Add i, 12
    Next
    Set s = p.Slides(1)
    For i = 0 To 1
        Set tb = s.Shapes.AddTextbox(1, 72 + 144 * i, 200 + 36 * i, 400, 100)
        tb.TextFrame.AutoSize = 0
        tb.Height = 100
        tb.TextFrame.TextRange.Text = "Kestrel words " & (i + 1)
        tb.Name = "Words " & (i + 1)
    Next
    Set tb = s.Shapes.AddTextbox(1, 72, 400, 200, 40)
    tb.TextFrame.TextRange.Text = "On its own"
    Set tb = s.Shapes.AddPicture(TinyBmp(), 0, -1, 600, 20, 40, 40)
    tb.AlternativeText = "DM1-T-007_v3.png"
    p.SaveAs path
    Set SKP_TestDeck = p
    out = "over=" & SKP_DeckOverlapCheck("-") & " ## " & ReportText()
    CloseReport
    out = out & " ## alt=" & SKP_DeckAltTextAudit() & " ## " & ReportText()
    CloseReport
    out = out & " ## none=" & SKP_DeckSlideLimit() & " report=" & (Not SKW_LastReport Is Nothing)
    If Not SKW_Std().Exists("page limits") Then SKW_Std().Add "page limits", New Collection
    Set c = SKW_Rows("Page limits")
    Set e = CreateObject("Scripting.Dictionary")
    e("heading") = "Volume II Data Presentation": e("max pages") = "1"
    c.Add e
    Set e = CreateObject("Scripting.Dictionary")
    e("heading") = "Volume IV Oral Presentation": e("max pages") = "2"
    c.Add e
    out = out & " ## limit=" & SKP_DeckSlideLimit() & " ## " & ReportText()
    CloseReport
    c.Remove c.Count: c.Remove c.Count
    SKW_SetStandardsPath prev
    p.Close
    Set SKP_TestDeck = was
    If mPPMine Then mPP.Quit
    TW_Deck171 = out
    Exit Function
Bad:
    TW_Deck171 = out & " ## ERROR " & Err.Number & " " & Err.Description
    On Error Resume Next
    CloseReport
    SKW_SetStandardsPath prev
    p.Close
    Set SKP_TestDeck = was
    If mPPMine Then mPP.Quit
End Function

' A cost workbook with the slips no cell shows, and the customer's blank form beside it. Run while TW_MakeBook's Excel is open.
Public Function TW_Book171() As String
    Dim wb As Object, fm As Object, f2 As Object, ws As Object, was As Object, out As String, i As Long
    SKW_Quiet = True
    Set was = SKX_TestBook
    On Error GoTo Bad
    out = "alone=" & SKX_BookAgainstForm()
    CloseReport
    Set wb = mXL.Workbooks.Add
    Set ws = wb.Worksheets(1)
    ws.Name = "Schedule B"
    ws.Range("A1").Value = "CLIN": ws.Range("B1").Value = "Description": ws.Range("C1").Value = "Hours": ws.Range("D1").Value = "Rate": ws.Range("E1").Value = "Amount"
    For i = 2 To 7
        ws.Cells(i, 1).Value = "000" & (i - 1) & "A": ws.Cells(i, 2).Value = "Kestrel item " & (i - 1): ws.Cells(i, 3).Value = 10 * i: ws.Cells(i, 4).Value = 5
        ws.Cells(i, 5).Formula = "=C" & i & "*D" & i
    Next
    ws.Range("E7").Value = 999
    ws.Range("E8").Formula = "=SUM(E2:E7)"
    ws.Range("E9").Formula = "=E8+Z99+LOG10(100)"
    ws.Range("E10").Formula = "=IF(D8="""",0,1)"
    ws.Range("A8").Value = "0002A"
    ws.Range("A11").Value = "0003A": ws.Range("A12").Value = "0003A (2)"
    Set fm = mXL.Workbooks.Add
    fm.Worksheets(1).Name = "Schedule B"
    For i = 1 To 5
        fm.Worksheets(1).Cells(1, i).Value = ws.Cells(1, i).Value
    Next
    For i = 2 To 8
        If i <> 5 Then fm.Worksheets(1).Cells(i, 1).Value = "000" & (i - 1) & "A"
    Next
    fm.Worksheets(1).Range("A9").Value = "0003A (2)"
    Set SKX_TestBook = wb
    out = out & " ## slips=" & SKX_BookFormulaSlips() & " ## " & ReportText()
    CloseReport
    out = out & " ## form=" & SKX_BookAgainstForm() & " ## " & ReportText()
    CloseReport
    fm.Worksheets(1).Copy                                 ' a second form open: both are named
    Set f2 = mXL.ActiveWorkbook
    out = out & " ## two=" & SKX_BookAgainstForm() & " names=" & fm.Name & ", " & f2.Name
    CloseReport
    f2.Close False
    fm.Close False
    wb.Close False
    Set SKX_TestBook = was
    TW_Book171 = out
    Exit Function
Bad:
    TW_Book171 = out & " ## ERROR " & Err.Number & " " & Err.Description
    On Error Resume Next
    CloseReport
    f2.Close False
    fm.Close False
    wb.Close False
    Set SKX_TestBook = was
End Function

' 1.71.0 (E30): Banned Phrases Review says "starter list" only when no workbook gives a phrase.
Public Function TW_Starter171(ByVal arg As String) As String
    Dim prev As String, d As Object, s As String, v As Variant
    SKW_Quiet = True
    prev = SKW_StandardsPath()
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.Content.Text = "Nothing to find."
    For Each v In Split(arg, "|")
        SKW_SetStandardsPath CStr(v)
        d.Activate
        d.Range(0, 0).Select
        s = s & " ## " & IIf(Len(v) > 0, "book", "none") & "=" & InStr(SKW_BannedPhrasesReview() & ReportText(), "starter list")
        CloseReport
    Next
    SKW_SetStandardsPath prev
    d.Close SaveChanges:=0
    TW_Starter171 = s
End Function

' 1.74.0 (D71): a cross-reference whose target is gone still shows its old words here; the leftovers list it and the clean copy says so.
' arg: a folder. Then what the Technical Edit window says of a fix Word stopped on (D42), the language with no name (D89), and where the
' deck's window goes: right, left, below, above, the corner.
Public Function TW_Small174(ByVal arg As String) As String
    Dim d As Object, s As String, r As Object, bad As Boolean, fx As Object, x As Object, stage As String
    SKW_Quiet = True
    On Error GoTo Oops
    stage = "document"
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Text = "Kestrel ground station" & vbCr & "The crew works from the ."
    d.Bookmarks.Add "KestrelPlace", d.Range(d.Paragraphs(1).Range.Start, d.Paragraphs(1).Range.End - 1)
    Set r = d.Range(d.Paragraphs(2).Range.End - 2, d.Paragraphs(2).Range.End - 2)
    d.Fields.Add r, -1, "REF KestrelPlace \h", False
    d.Fields.Update
    d.SaveAs2 FileName:=arg & "\Kestrel refs.docx", FileFormat:=wdFormatXMLDocument
    s = "good: " & SKW_PreDeliveryLeftovers()
    CloseReport
    d.Activate
    s = s & " copy=" & Replace(SKW_MetadataCleanCopy(arg & "\Kestrel refs good.docx"), vbCr, " / ")
    d.Bookmarks("KestrelPlace").Delete
    d.Save
    stage = "leftovers"
    d.Activate
    s = s & " ## gone: " & SKW_PreDeliveryLeftovers() & " " & ReportText()
    CloseReport
    d.Activate
    stage = "copy"
    s = s & " ## copy: " & Replace(SKW_MetadataCleanCopy(arg & "\Kestrel refs clean.docx"), vbCr, " / ")
    s = s & " ## shows=[" & Replace(d.Paragraphs(2).Range.Text, vbCr, "") & "]"
    stage = "waits"
    Set fx = SKW_Json("{""key"": ""xref_old|1"", ""do"": ""update"", ""para"": 2, ""context"": ""The crew works from the"", ""shown"": ""x"", ""old"": ""KestrelPlace""}")
    Set x = SKW_XrWaits(d, fx, bad)
    s = s & " ## waits: found=" & CStr(Not (x Is Nothing)) & " stopped=" & bad
    Set x = SKW_XrWaits(Nothing, fx, bad)
    s = s & " none: found=" & CStr(Not (x Is Nothing)) & " stopped=" & bad & " says=" & SKW_XrLostWords(1) & "/" & SKW_XrLostWords(2) & "/" & SKW_XrLostWords(0)
    d.Close SaveChanges:=0
    Set d = Nothing
    stage = "place"
    s = s & " ## language=" & SKP_LangName(-2) & "/" & SKP_LangName(1036)
    s = s & " ## place=" & frmSKWBrand.BesideAt(0, 0, 1000, 900, 0, 0, 1920, 1040, 750, 800) & ";" & frmSKWBrand.BesideAt(900, 100, 1920, 900, 0, 0, 1920, 1040, 750, 800) & ";" & _
        frmSKWBrand.BesideAt(300, 0, 1500, 400, 0, 0, 1920, 1200, 750, 800) & ";" & frmSKWBrand.BesideAt(300, 810, 1500, 1200, 0, 0, 1920, 1200, 750, 800) & ";" & _
        frmSKWBrand.BesideAt(-8, -8, 1928, 1048, 0, 0, 1920, 1040, 750, 800)
    Unload frmSKWBrand
    TW_Small174 = s
    Exit Function
Oops:
    TW_Small174 = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    CloseReport
    If Not d Is Nothing Then d.Close SaveChanges:=0
End Function

' 1.74.0 (D42): two choices with the same words. The first one's comment has a reply, so it stays; the second still gets its own. arg: a folder
Public Function TW_SameWords174(ByVal arg As String) As String
    Dim d As Object, s As String, fso As Object, eff As String, j As String, c As Object, prev As String
    SKW_Quiet = True
    prev = SK_LinkFolder()
    On Error GoTo Oops
    SK_SetLinkFolder ""
    Set fso = CreateObject("Scripting.FileSystemObject")
    eff = arg & "\Kestrel Same"
    If fso.FolderExists(eff) Then fso.DeleteFolder eff, True
    fso.CreateFolder eff
    fso.CreateFolder eff & "\Stationkeeper Data"
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    d.Content.Text = "The kestrel flies from one GCS in spring." & vbCr & "Crews rest between flights." & vbCr & "A second GCS waits by the harbor in the fall."
    d.SaveAs2 FileName:=eff & "\Kestrel same.docx", FileFormat:=wdFormatXMLDocument
    j = "{'format': 1, 'written': '2026-12-31 10:00', 'volumes': {'Volume I': {'draft': 'Kestrel same.docx', 'checked': '2026-12-31 10:00', 'undone': 0, 'choices': [" & _
        "{'term': 'GCS', 'para': 1, 'context': 'The kestrel flies from one GCS in spring.', 'at': 27, 'find': 'GCS', 'comment': 'On purpose: GCS is left as the acronym here. Please keep it this way.'}, " & _
        "{'term': 'GCS', 'para': 3, 'context': 'A second GCS waits by the harbor in the fall.', 'at': 9, 'find': 'GCS', 'comment': 'On purpose: GCS is left as the acronym here. Please keep it this way.'}]}}}"
    SKW_WriteUtf8 eff & "\Stationkeeper Data\on_purpose.json", Replace(j, "'", """")
    s = "first: " & SKW_ShowChoicesOnPurpose("") & " n=" & d.Comments.Count
    d.Comments(1).Replies.Add d.Comments(1).Range, "Why is it?"
    s = s & " ## again: " & SKW_ShowChoicesOnPurpose("") & " at="
    For Each c In d.Comments
        If c.Range.Text Like "On purpose*" Then s = s & "[" & d.Range(0, c.Scope.Start).Paragraphs.Count & "]"
    Next
    d.Close SaveChanges:=0
    SK_SetLinkFolder prev
    TW_SameWords174 = s
    Exit Function
Oops:
    TW_SameWords174 = s & " ## ERROR " & Err.Number & " " & Err.Description
    On Error Resume Next
    SK_SetLinkFolder prev
    d.Close SaveChanges:=0
End Function

' 1.75.0 (item 312). D116: Pre-Delivery Leftovers lists 300 of a document's Stationkeeper properties and counts them all. D89: how wide the
' deck's window opens (room at the right; only half the screen free; the left side free; too little room; room below), and the window at its
' full width, narrowed, and at its least.
Public Function TW_Small175() As String
    Dim d As Object, i As Long, s As String, stage As String, t As String, w As Variant, frm As Object
    SKW_Quiet = True
    On Error GoTo Oops
    stage = "properties"
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    For i = d.CustomDocumentProperties.Count To 1 Step -1    ' what the template brought along
        d.CustomDocumentProperties(i).Delete
    Next
    For i = 1 To 305
        d.CustomDocumentProperties.Add Name:="Stationkeeper Kestrel " & i, LinkToContent:=False, Type:=4, Value:="x"
    Next
    s = "leftovers: " & SKW_PreDeliveryLeftovers()
    t = ReportText()
    s = s & " rows=" & (UBound(Split(t, "File property Stationkeeper Kestrel ")))
    CloseReport
    d.Close SaveChanges:=0
    Set d = Nothing
    stage = "fit"
    s = s & " ## fit=" & frmSKWBrand.FitAt(0, 0, 1000, 900, 0, 0, 1920, 1040, 750, 800, 600) & ";" & frmSKWBrand.FitAt(0, 0, 1250, 1040, 0, 0, 1920, 1040, 750, 800, 600) & ";" & _
        frmSKWBrand.FitAt(700, 0, 1920, 1040, 0, 0, 1920, 1040, 750, 800, 600) & ";" & frmSKWBrand.FitAt(-8, -8, 1928, 1048, 0, 0, 1920, 1040, 750, 800, 600) & ";" & _
        frmSKWBrand.FitAt(0, 0, 1250, 380, 0, 0, 1920, 1200, 750, 800, 600)
    Unload frmSKWBrand
    stage = "window"
    SKW_TeForDeck = True
    For Each w In Array(560, 480, 430, 300)
        Set frm = New frmSKWTechEdit
        s = s & " ## at " & w & ": " & frm.TestNarrow(CSng(w))
        Unload frm
        Set frm = Nothing
    Next
    SKW_TeForDeck = False
    TW_Small175 = s
    Exit Function
Oops:
    TW_Small175 = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    SKW_TeForDeck = False
    On Error Resume Next
    CloseReport
    If Not d Is Nothing Then d.Close SaveChanges:=0
End Function

' 1.76.0 (B29): each line of a text file the Stationkeeper app's own code wrote (tools/macro_fixtures.py there).
Private Function FileLines(ByVal p As String) As Variant
    Dim st As Object, s As String
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    st.LoadFromFile p
    s = Replace(st.ReadText, vbCrLf, vbLf)
    st.Close
    If Right$(s, 1) = vbLf Then s = Left$(s, Len(s) - 1)
    FileLines = Split(s, vbLf)
End Function

' 1.76.0 (B29): one workbook with cells that cannot be used, read by Check This Workbook: the app's line for each, word for
' word, and no others. arg: the folder with Wrong cells.xlsx and Wrong cells.txt
Public Function TW_WrongCells176(ByVal folder As String) As String
    Dim s As String, v As Variant, t As String, p As String, stamp As Date, n As Long, miss As String
    SKW_Quiet = True
    On Error GoTo Oops
    p = folder & "\Wrong cells.xlsx"
    stamp = FileDateTime(p)
    s = "check: " & SKW_CheckWorkbook(p) & " same=" & (FileDateTime(p) = stamp)
    t = ReportText()
    CloseReport
    For Each v In FileLines(folder & "\Wrong cells.txt")
        n = n + 1
        If InStr(1, t, "| " & v & " |", vbBinaryCompare) = 0 Then miss = miss & "{" & v & "}"
    Next
    TW_WrongCells176 = s & " ## app=" & n & " macros=" & UBound(Split(t, " was typed. It accepts ")) & " missing=" & miss & " ## " & t
    Exit Function
Oops:
    TW_WrongCells176 = s & " ## ERROR: " & Err.Number & " " & Err.Description
    On Error Resume Next
    CloseReport
End Function

' 1.76.0 (B29): a new workbook refuses what the app's refuses, with the same words. Each column of each tab is compared with the
' app's text; then values are put in a few cells and Excel is asked whether they keep the rule.
' arg: a folder with Allowed values.txt, where a new workbook of each kind is made
Public Function TW_Refuses176(ByVal folder As String) As String
    Dim s As String, stage As String, want As Object, v As Variant, a() As String, kind As Variant, p As String, xl As Object, wb As Object, ws As Object
    Dim c As Long, col As String, k As String, dv As Object, off As String, n As Long, nRows As Long, r As Long, got As String, i As Long, f As String, t As Variant
    SKW_Quiet = True
    On Error GoTo Oops
    Set want = CreateObject("Scripting.Dictionary")
    For Each v In FileLines(folder & "\Allowed values.txt")
        a = Split(v, vbTab)
        want(a(0) & "|" & a(1)) = v
    Next
    Set xl = CreateObject("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    For Each kind In Array("Global Standards", "Effort Standards")
        stage = "make " & kind
        p = folder & "\Refuses " & kind & ".xlsx"
        Call SKW_NewWorkbook(p, CStr(kind), "Kestrel")
        Set wb = xl.Workbooks.Open(FileName:=p, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
        n = 0: nRows = 0: off = ""
        ' The tab: each row is the app's row for that column.
        stage = "tab " & kind
        Set ws = wb.Worksheets(SKW_ALLOWED_TAB)
        r = 2
        Do While Len(CStr(ws.Cells(r, 1).Value)) > 0
            a = Split(want(ws.Cells(r, 1).Value & "|" & ws.Cells(r, 2).Value) & String$(5, vbTab), vbTab)
            got = ""
            For i = 4 To ws.UsedRange.Columns.Count
                If Len(CStr(ws.Cells(r, i).Value)) > 0 Then got = got & vbTab & CStr(ws.Cells(r, i).Value)
            Next
            k = ""
            For i = 5 To UBound(a)
                If Len(a(i)) > 0 Then k = k & vbTab & a(i)
            Next
            If CStr(ws.Cells(r, 3).Value) <> a(3) Or got <> k Or Len(a(3)) = 0 Then off = off & "{tab " & ws.Cells(r, 1).Value & "|" & ws.Cells(r, 2).Value & "}"
            nRows = nRows + 1
            r = r + 1
        Loop
        s = s & " ## " & kind & ": head=" & ws.Range("A1").Value & "|" & ws.Range("B1").Value & "|" & ws.Range("C1").Value & "|" & ws.Range("D1").Value & " about=" & (ws.Cells(r + 1, 1).Value = SKW_ALLOWED_ABOUT)
        ' The columns: the rule, its message and that it stops.
        stage = "columns " & kind
        For Each ws In wb.Worksheets
            If ws.Name <> "Read me" And ws.Name <> SKW_ALLOWED_TAB Then
                ws.Activate
                For c = 1 To LastHeader(ws)
                    col = CStr(ws.Cells(1, c).Value)
                    k = ""
                    If want.Exists(ws.Name & "|" & col) Then
                        a = Split(want(ws.Name & "|" & col), vbTab)
                        k = a(2)
                    End If
                    ws.Cells(2, c).Select
                    Set dv = ws.Cells(2, c).Validation
                    i = 0: f = ""
                    On Error Resume Next
                    i = dv.Type
                    f = dv.Formula1
                    On Error GoTo Oops
                    If k = "choice" Or k = "switch" Or k = "number" Then
                        n = n + 1
                        If i <> IIf(k = "number", 7, 3) Then
                            off = off & "{type " & ws.Name & "|" & col & "=" & i & "}"
                        ElseIf dv.ErrorMessage <> a(4) Or dv.ErrorTitle <> ws.Name Or dv.AlertStyle <> 1 Or Not dv.ShowError Or Not dv.IgnoreBlank Then
                            off = off & "{message " & ws.Name & "|" & col & "}"
                        ElseIf k = "number" And f <> SKW_AllowedFormula(ws.Name, col, ws.Cells(2, c).Address(False, False)) Then
                            off = off & "{rule " & ws.Name & "|" & col & "=" & f & "}"
                        ElseIf k <> "number" Then
                            If Left$(f, 1) = "=" Then f = WordsAt(wb, f)
                            If f <> SKW_Choices(ws.Name, col) Then off = off & "{words " & ws.Name & "|" & col & "=" & f & "}"
                        End If
                    ElseIf k = "form" Or SKW_KnownTab(ws.Name) Then
                        If i <> 0 Then off = off & "{not asked " & ws.Name & "|" & col & "}"
                    End If
                Next
            End If
        Next
        s = s & " rows=" & nRows & " columns=" & n & " off=" & off
        ' What Excel says of a value: kept is True, refused is False.
        stage = "values " & kind
        Set ws = wb.Worksheets("Styles")
        For c = 1 To LastHeader(ws)
            col = CStr(ws.Cells(1, c).Value)
            If col = "Size (pt)" Or col = "Alignment" Or col = "Bold" Then
                s = s & " " & col & ":"
                For Each t In IIf(col = "Size (pt)", Array(11, 0, "eleven", "=table_size"), IIf(col = "Bold", Array(True, "maybe"), Array("Justified", "Middle")))
                    ws.Cells(40, c).NumberFormat = IIf(VarType(t) = vbString, "@", "General")
                    ws.Cells(40, c).Value = t
                    s = s & IIf(ws.Cells(40, c).Validation.Value, "yes,", "no,")
                Next
            End If
        Next
        wb.Close False
        Set wb = Nothing
    Next
    xl.Quit
    TW_Refuses176 = s
    Exit Function
Oops:
    TW_Refuses176 = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    If Not xl Is Nothing Then xl.Quit
End Function

' 1.76.0 (D70): what the tools use from the standards in force, one line a row, A to Z: every Approved row of the standards
' tabs, and each table type with its looks worked out. Cells that are only labels are left out.
Private Function InForce() As Collection
    Dim c As New Collection, t As Variant, r As Object, k As Variant, line As String, one As String, st As String, v As Variant, skip As String
    skip = "|id|from|*own|status|changed|volume|notes|category|used on|menu group|show in menu|tags|owner|"
    For Each t In Array("Styles", "Page setups", "Captions", "Fonts allowed", "Heading numbering", "List numbering", "Settings")
        For Each r In SKW_WbRows(CStr(t))
            st = ""
            If r.Exists("status") Then st = LCase$(Trim$(r("status")))
            If st = "" Or st = "approved" Then
                line = ""
                For Each k In r.Keys
                    If InStr(skip, "|" & k & "|") = 0 And Len(Trim$(CStr(r(k)))) > 0 And LCase$(CStr(r(k))) <> "none" Then PutIn line, k & "=" & CStr(r(k))
                Next
                AddSorted c, t & ": " & line
            End If
        Next
    Next
    For Each v In Split(Replace(DumpStd(), "}", "}" & vbLf), vbLf)
        one = Trim$(v)
        If Left$(one, 1) = "{" Then AddSorted c, one
    Next
    Set InForce = c
End Function

' Adds a cell to a row's line in A to Z order, so the order of the columns does not matter.
Private Sub PutIn(ByRef line As String, ByVal one As String)
    Dim a As Variant, i As Long, s As String, done As Boolean
    If Len(line) = 0 Then line = one: Exit Sub
    a = Split(line, "; ")
    For i = LBound(a) To UBound(a)
        If Not done And StrComp(one, a(i), vbTextCompare) < 0 Then s = s & "; " & one: done = True
        s = s & "; " & a(i)
    Next
    If Not done Then s = s & "; " & one
    line = Mid$(s, 3)
End Sub

Private Sub AddSorted(ByVal c As Collection, ByVal s As String)
    Dim i As Long
    For i = 1 To c.Count
        If StrComp(s, c(i), vbTextCompare) < 0 Then c.Add s, , i: Exit Sub
    Next
    c.Add s
End Sub

' 1.76.0 (D70): an effort's own set that differs in every kind of value (made by the app). Its workbook laid over the Global one
' must give the tools what the effort's whole set gives. arg: the folder with the three Kestrel set workbooks
Public Function TW_EffortSet176(ByVal folder As String) As String
    Dim s As String, prev As String, prevE As String, a As Collection, b As Collection, g As Collection, i As Long, j As Long, off As String, n As Long, stage As String, d As Object
    SKW_Quiet = True
    prev = SKW_StandardsPath(): prevE = SKW_EffortStdPath()
    On Error GoTo Oops
    stage = "whole"
    SKW_SetEffortStdPath ""
    SKW_SetStandardsPath folder & "\Kestrel set (whole).xlsx"
    Set a = InForce()
    stage = "global"
    SKW_SetStandardsPath folder & "\Kestrel set (Global).xlsx"
    Set g = InForce()
    s = "over none=[" & SKW_EffortOver() & "]"
    stage = "laid"
    SKW_SetEffortStdPath folder & "\Kestrel set (effort).xlsx"
    Set b = InForce()
    i = 1: j = 1
    Do While i <= a.Count Or j <= b.Count
        If i > a.Count Then
            off = off & "{only laid: " & b(j) & "}": j = j + 1
        ElseIf j > b.Count Then
            off = off & "{only whole: " & a(i) & "}": i = i + 1
        ElseIf a(i) = b(j) Then
            n = n + 1: i = i + 1: j = j + 1
        ElseIf StrComp(a(i), b(j), vbTextCompare) < 0 Then
            off = off & "{only whole: " & a(i) & "}": i = i + 1
        Else
            off = off & "{only laid: " & b(j) & "}": j = j + 1
        End If
    Loop
    s = s & " ## rows=" & n & " of " & a.Count & " global=" & g.Count & " ## off=" & off & " ## std=" & SKW_StdNote() & " ## over=" & SKW_EffortOver() & " ## looks=" & SKW_TableRolesSource()
    stage = "unreadable"
    i = FreeFile
    Open folder & "\Broken_Effort_Standards.xlsx" For Output As #i
    Print #i, "not a workbook"
    Close #i
    SKW_SetEffortStdPath folder & "\Broken_Effort_Standards.xlsx"
    s = s & " ## broken=" & SKW_EffortOver()
    SKW_SetEffortStdPath folder & "\Kestrel set (effort).xlsx"
    stage = "values"
    Set d = Documents.Add
    d.Activate
    s = s & " ## body font=" & SKW_ValFor("font") & " size=" & SKW_ValFor("size") & " old=[" & SKW_ValFor("font", "KS Old") & "]"
    d.Close SaveChanges:=0
    Set d = Nothing
    SKW_SetStandardsPath prev
    SKW_SetEffortStdPath prevE
    TW_EffortSet176 = s
    Exit Function
Oops:
    TW_EffortSet176 = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    On Error Resume Next
    If Not d Is Nothing Then d.Close SaveChanges:=0
    SKW_SetStandardsPath prev
    SKW_SetEffortStdPath prevE
End Function

' 1.74.0 (D72): an allowed font only a complex script slot has is used, not only listed (an East Asian slot goes the same way). PowerPoint
' keeps a font in a slot only when the font has that script, and says nothing when it does not: held says whether it did.
' arg: the standards workbook (Fonts allowed: Arial and Times New Roman)
Public Function TW_SlotFont174(ByVal arg As String) As String
    Dim p As Object, s As String, was As Object, prev As String, prevE As String, v As Variant, pick As String
    SKW_Quiet = True
    prev = SKW_StandardsPath(): prevE = SKW_EffortStdPath()
    Set was = SKP_TestDeck
    On Error GoTo Bad
    SKW_SetEffortStdPath ""
    SKW_SetStandardsPath arg
    For Each v In SKP_AllowedFonts()
        If StrComp(CStr(v), "Arial", vbTextCompare) <> 0 Then pick = CStr(v): Exit For
    Next
    Set mPP = CreateObject("PowerPoint.Application")
    mPPMine = (mPP.Presentations.Count = 0)
    Set p = mPP.Presentations.Add(0)
    p.Slides.Add 1, 11
    ThemeTo p, "Arial"
    p.Slides(1).Shapes(1).TextFrame.TextRange.Text = "Kestrel crews"
    p.Slides(1).Shapes(1).TextFrame.TextRange.Font.NameComplexScript = pick
    Set SKP_TestDeck = p
    s = "font=" & pick & " held=" & (p.Slides(1).Shapes(1).TextFrame.TextRange.Font.NameComplexScript = pick) & " ## " & SKP_DeckFontAudit()
    s = s & " ## " & ReportText()
    CloseReport
    GoTo Tidy
Bad:
    s = s & " ## ERROR " & Err.Number & " " & Err.Description
    Resume Tidy
Tidy:
    On Error Resume Next
    CloseReport
    SKW_SetStandardsPath prev
    SKW_SetEffortStdPath prevE
    p.Saved = -1
    p.Close
    Set SKP_TestDeck = was
    If mPPMine Then mPP.Quit
    TW_SlotFont174 = s
End Function

' ---------------------------------------------------------------------
' 1.77.0 (NC-2): people's names. Made-up names only.
' ---------------------------------------------------------------------
' The rules against the app's own answers (tools/macro_fixtures.py in its repository), ordinary words as the app's test has them.
' folder: the one with Names lists.txt and Names cases.txt
Public Function TW_NameRules177(ByVal folder As String) As String
    Dim v As Variant, s As String, k As String, n As Long, off As String, nm As String, cases As Long, w As Variant
    Dim people As Collection, keep As Collection, known As Object, want As String, got As String, paras As Collection, x As Object, i As Long
    On Error GoTo Oops
    For Each v In FileLines(folder & "\Names lists.txt")
        n = n + 1
        k = Split(v, vbTab)(0)
        If SKW_NrList(k) <> Mid$(v, Len(k) + 2) Then off = off & "{" & k & "}"
    Next
    s = "lists=" & n & " off=" & off
    off = ""
    For Each v In Split(Join(FileLines(folder & "\Names cases.txt"), vbLf) & vbLf & "CASE" & vbTab & "end", vbLf)
        k = Split(v & vbTab, vbTab)(0)
        If k = "CASE" Then
            If cases > 0 Then
                SKW_NrSpeller known
                SKW_NrStart people, keep, CreateObject("Scripting.Dictionary")
                For i = 1 To paras.Count
                    SKW_NrPara i - 1, paras(i)
                Next
                got = ""
                For Each x In SKW_NrFind()
                    got = got & x("para") & vbTab & x("at") & vbTab & x("raw") & vbTab & IIf(Len(x("choices")) > 0, Replace(x("choices"), "|", " / "), x("fix")) & vbTab & x("why") & vbLf
                Next
                If got <> want Then off = off & "{" & nm & ": " & Replace(Replace(got, vbTab, ","), vbLf, ";") & "}"
            End If
            cases = cases + 1
            nm = Split(v, vbTab)(1)
            Set people = New Collection: Set keep = New Collection: Set paras = New Collection
            Set known = CreateObject("Scripting.Dictionary")
            want = ""
        ElseIf k = "KNOWN" Then
            For Each w In Split(Mid$(v, 7), " ")
                known(CStr(w)) = True
            Next
        ElseIf k = "PERSON" Or k = "KEEP" Then
            Set x = CreateObject("Scripting.Dictionary")
            x("name") = Split(v, vbTab)(1)
            If k = "KEEP" Then
                keep.Add x
            Else
                x("from") = Split(v, vbTab)(2)
                people.Add x
            End If
        ElseIf k = "PARA" Then
            paras.Add Mid$(v, 6)
        ElseIf k = "PLACE" Then
            want = want & Mid$(v, 7) & vbLf
        End If
    Next
    SKW_NrSpeller Nothing
    TW_NameRules177 = s & " ## cases=" & cases - 1 & " off=" & off
    Exit Function
Oops:
    TW_NameRules177 = s & " ## ERROR: " & Err.Number & " " & Err.Description & " in " & nm
    SKW_NrSpeller Nothing
End Function

Private Function NameStates() As String
    Dim v As Variant
    For Each v In Split(SKW_TwKinds(), vbLf)
        If Split(v, "|")(0) = "names" Then NameStates = Split(v, "|")(2) & "/" & Split(v, "|")(3) & "/" & Split(v, "|")(4)
    Next
End Function

Private Function NameNum(ByVal words As String) As Long
    Dim v As Variant
    For Each v In Split(SKW_TwItems("names"), vbLf)
        If NameNum = 0 And InStr(v, words) > 0 Then NameNum = CLng(Split(v, "|")(0))
    Next
End Function

' The Technical Edit window on people's names, in a made-up Kestrel draft with names in the text, a table, a footnote, a text
' box and the second section's header. Run with Effort B published with the "nm" list of people.
Public Function TW_Names177() As String
    Dim d As Object, d2 As Object, r As Object, s As String, stage As String, dd As String, st As String, t0 As Single, secs As Long, i As Long, c As Object, p As String
    SKW_Quiet = True
    SKW_ForgetEffort
    SKW_TeForget
    On Error GoTo Bad
    stage = "setup"
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    dd = SKW_XsDataDir(d)
    d.Content.Text = "Robert Tanner leads the crew." & vbCr & "Our lead is Robret Tanner, and Bob Tanner signs." & vbCr & "Ellen Voss is here. Ellen Voss writes; Ellen Vos does not." & vbCr & "Jon Smith checks it." & vbCr
    Set r = d.Range(d.Content.End - 1, d.Content.End - 1)
    d.Tables.Add(r, 1, 2).Cell(1, 2).Range.Text = "Robert Taner"
    d.Footnotes.Add d.Range(d.Paragraphs(1).Range.End - 1, d.Paragraphs(1).Range.End - 1), , "Mr. Tannor agreed."
    d.Shapes.AddTextbox(1, 300, 500, 150, 40, d.Paragraphs(2).Range).TextFrame.TextRange.Text = "Lead: Robert Tannr"   ' its anchor takes a place before the misspelled name (1.78.0)
    d.Content.InsertParagraphAfter
    d.Range(d.Content.End - 1, d.Content.End - 1).InsertBreak wdSectionBreakNextPage
    d.Sections(2).Headers(wdHeaderFooterPrimary).LinkToPrevious = False
    d.Sections(1).Headers(wdHeaderFooterPrimary).Range.Text = "Kestrel, Robert Tanner"
    d.Sections(2).Headers(wdHeaderFooterPrimary).Range.Text = "Robrt Tanner, Kestrel"
    d.Sections(2).Headers(wdHeaderFooterPrimary).Shapes.AddTextbox(1, 300, 20, 150, 30, d.Sections(2).Headers(wdHeaderFooterPrimary).Range).TextFrame.TextRange.Text = "Signed: Robert Tanmer"   ' D121
    st = d.Content.Text
    stage = "open"
    st = SKW_TwOpen("names")
    Load frmSKWTechEdit
    frmSKWTechEdit.Reload st
    s = "data=" & (Len(dd) > 0) & " ## first: " & frmSKWTechEdit.TestState()
    SKW_TwShow NameNum("[Robret Tanner]")
    s = s & " ## show=" & Selection.Text
    stage = "right"
    s = s & " ## right=" & SKW_TwRight(NameNum("[Bob Tanner]")) & " now=" & NameStates() & " file=" & SKW_ReadUtf8(dd & "\names_right_word.json")
    frmSKWTechEdit.Reload SKW_TwAgain()
    s = s & " ## again=" & NameStates() & " bob=" & NameNum("[Bob Tanner]")
    stage = "fix"
    s = s & " ## all: " & frmSKWTechEdit.TestPress("tick")
    SKW_TwTick NameNum("[Jon Smith]"), True
    s = s & " ## fix: " & frmSKWTechEdit.TestPress("fix")
    s = s & " ## after=" & NameStates()                    ' read again, with the old spellings still there as tracked deletions
    s = s & " ## revs=" & (d.Revisions.Count > 0) & " track=" & d.TrackRevisions & " comments="
    For Each c In d.Comments
        If Left$(c.Range.Text, 15) = "People's names:" Then i = i + 1
    Next
    s = s & i
    stage = "undo"
    d.Undo 1
    s = s & " ## undone=" & (InStr(d.Content.Text, "Robret Tanner") > 0) & "/" & (d.Revisions.Count = 0)
    SKW_TwAgain
    SKW_TwTickKind "names"
    SKW_TwFix
    stage = "text"
    d.AcceptAllRevisions
    s = s & " ## text=" & Replace(Replace(Replace(Replace(d.Content.Text, vbCr, " / "), Chr$(7), ""), Chr$(2), ""), Chr$(5), "") & " note=" & d.StoryRanges(wdFootnotesStory).Text & " box=" & d.Shapes(1).TextFrame.TextRange.Text & _
        " head=" & d.Sections(1).Headers(wdHeaderFooterPrimary).Range.Text & d.Sections(2).Headers(wdHeaderFooterPrimary).Range.Text & _
        " headbox=" & d.Sections(2).Headers(wdHeaderFooterPrimary).Range.ShapeRange(1).TextFrame.TextRange.Text
    Unload frmSKWTechEdit
    stage = "over"                                         ' D119: an effort linked and no Global Standards workbook
    p = SKW_StandardsPath()
    SKW_SetStandardsPath ""
    s = s & " ## none=" & (SKW_Workbook() Is Nothing) & " over=" & SKW_EffortOver()
    SKW_SetStandardsPath p
    d.Close SaveChanges:=0
    stage = "long"
    Set d = Documents.Add(Template:=ThisDocument.FullName)
    d.TrackRevisions = False
    st = ""
    For i = 1 To 3000
        st = st & "The Kestrel crew keeps its plan for the bench, the runway and the tower, and " & i & " parts wait on the shelf until the next flight. " & _
            IIf(i Mod 20 = 0, "Robert Tanner", "The chief engineer") & " checks each one by hand" & IIf(i Mod 300 = 0, " with Robret Tanner", "") & ". The array weighs 12 kg." & vbCr
    Next
    d.Content.Text = st
    t0 = Timer
    SKW_TwOpen "names"
    secs = CLng(Timer - t0)
    If secs < 0 Then secs = secs + 86400
    s = s & " ## long=" & secs & " s found=" & NameStates()
    GoTo Tidy
Bad:
    s = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    Resume Tidy
Tidy:
    On Error Resume Next
    If stage = "over" Then SKW_SetStandardsPath p
    Unload frmSKWTechEdit
    d.Close SaveChanges:=0
    Kill dd & "\names_right_word.json"
    SKW_TeForget
    TW_Names177 = s
End Function

' The same row beside PowerPoint. path: the deck to make.
Public Function TW_DeckNames177(ByVal path As String) As String
    Dim p As Object, x As Object, sl As Object, s As String, stage As String, v As Variant, dd As String, n As Long
    SKW_Quiet = True
    SKW_ForgetEffort
    SKW_TeForget
    On Error GoTo Bad
    stage = "setup"
    Set mPP = CreateObject("PowerPoint.Application")
    mPPMine = (mPP.Presentations.Count = 0)
    Set p = mPP.Presentations.Add(-1)
    Set sl = p.Slides.AddSlide(1, p.Designs(1).SlideMaster.CustomLayouts(2))
    sl.Shapes(1).TextFrame.TextRange.Text = "Kestrel Team"
    sl.Shapes(2).TextFrame.TextRange.Text = "Robret Tanner leads the crew." & vbCr & "Bob Tanner signs."
    sl.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text = "Thank Robert Taner."
    p.SaveAs path
    Set SKP_TestDeck = p
    dd = SKW_XsDataDir(p)
    stage = "open"
    SKP_TwOpen
    s = "names=" & Replace(SKP_TwItems("names"), vbLf, " ; ") & " ## notes=" & Replace(SKP_TwItems("n:names"), vbLf, " ; ")
    stage = "right"
    For Each v In Split(SKP_TwItems("names"), vbLf)
        If InStr(v, "[Bob Tanner]") > 0 Then n = CLng(Split(v, "|")(0))
    Next
    s = s & " ## right=" & SKP_TwRight(n) & " left=" & Replace(SKP_TwItems("names"), vbLf, " ; ")
    stage = "fix"
    SKP_TwTickKind "names"
    s = s & " ## fix: " & SKP_TwFix()
    For Each x In mPP.Presentations
        If InStr(x.Name, " - edited ") > 0 Then s = s & " ## copy=" & Replace(x.Slides(1).Shapes(2).TextFrame.TextRange.Text, vbCr, " / ") & " notes=" & x.Slides(1).NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text: x.Saved = -1: x.Close: Exit For
    Next
    GoTo Tidy
Bad:
    s = s & " ## ERROR at " & stage & ": " & Err.Number & " " & Err.Description
    Resume Tidy
Tidy:
    On Error Resume Next
    p.Saved = -1
    Kill dd & "\names_right_word.json"
    Kill dd & "\tech_edit_word.json"
    SKW_TeForget
    TW_CloseDeck
    TW_DeckNames177 = s
End Function
