Attribute VB_Name = "SKX_Book"
' =====================================================================
' Stationkeeper Tools for Excel, run from Word.
' They check the workbook open in Excel (they never start Excel on their own
' for this or open a file), write their reports as Word documents, and change
' a workbook only in a copy saved beside it.
'   BookFormulaErrors, BookBrokenNames, BookExternalLinks, BookHiddenContent,
'   BookLeftovers, BookBannedPhrases, BookAcronymCheck, BookFontAudit,
'   BookMergedCells, BookDeliveryCopy
' =====================================================================
Option Explicit

Public SKX_TestBook As Object      ' tests: the workbook to check, so a person's open workbooks are never touched
Private mWhy As String
Private Const MAXCELLS As Long = 20000

' Checks the workbook open in Excel in one go and makes one report: formula errors, broken names, links to other files, hidden sheets, rows and columns, leftovers (notes, comments, placeholders), banned phrases, acronyms, fonts and merged cells. Leave checks out with the DeliveryCheckSkip setting. Changes nothing.
Public Sub BookCheck()
    If SKW_IsQuiet() Then Exit Sub
    SKW_Show SKX_BookCheck()
End Sub

' Saves a delivery copy of the open workbook beside it ("<name> - delivery.xlsx"): comments and notes out, links to other files turned into values, personal details out. The open workbook is not changed.
Public Sub BookDeliveryCopy()
    If SKW_IsQuiet() Then Exit Sub
    SKW_Say SKX_BookDeliveryCopy("")
End Sub

' ---------------------------------------------------------------------
Public Function SKX_Book() As Object
    Dim xl As Object, wb As Object
    mWhy = ""
    If Not SKX_TestBook Is Nothing Then Set SKX_Book = SKX_TestBook: Exit Function
    On Error Resume Next
    Set xl = GetObject(, "Excel.Application")
    On Error GoTo 0
    If xl Is Nothing Then mWhy = "Open the workbook in Excel first. The tools check the workbook that is open; they never open one on their own.": Exit Function
    On Error Resume Next
    Set wb = xl.ActiveWorkbook
    On Error GoTo 0
    If wb Is Nothing Then
        If xl.Workbooks.Count = 1 Then
            Set wb = xl.Workbooks(1)
        Else
            mWhy = IIf(xl.Workbooks.Count = 0, "Open the workbook in Excel first.", "Several workbooks are open. Click in the one to check, then run this again.")
            Exit Function
        End If
    End If
    Set SKX_Book = wb
End Function

Private Function StartBook(ByVal title As String, ByRef wb As Object) As String
    Set SKW_LastReport = Nothing
    Set wb = SKX_Book()
    If wb Is Nothing Then StartBook = mWhy: Exit Function
    SKW_Status title & ": " & wb.Name & "..."
End Function

' Cells holding typed text (not formulas, not numbers), capped.
Private Function TextCells(ByVal ws As Object) As Collection
    Dim c As New Collection, r As Object, cel As Object
    On Error Resume Next
    Set r = ws.UsedRange.SpecialCells(2, 2)   ' xlCellTypeConstants, xlTextValues
    On Error GoTo 0
    If r Is Nothing Then Set TextCells = c: Exit Function
    For Each cel In r.Cells
        c.Add cel
        If c.Count >= MAXCELLS Then Exit For
    Next
    Set TextCells = c
End Function

Private Function Addr(ByVal cel As Object) As String
    Addr = cel.Address(False, False)
End Function

' ---------------------------------------------------------------------
Public Function SKX_BookFormulaErrors() As String
    Dim wb As Object, msg As String, rows As New Collection, ws As Object, r As Object, cel As Object, n As Long, t As Variant
    msg = StartBook("Formula errors", wb)
    If Len(msg) > 0 Then SKX_BookFormulaErrors = msg: Exit Function
    For Each ws In wb.Worksheets
        For Each t In Array(-4123, 2)   ' formulas, constants
            Set r = Nothing
            On Error Resume Next
            Set r = ws.UsedRange.SpecialCells(t, 16)   ' xlErrors
            On Error GoTo 0
            If Not r Is Nothing Then
                For Each cel In r.Cells
                    n = n + 1
                    If n <= 1000 Then rows.Add SKW_Row(ws.Name, Addr(cel), cel.Text, IIf(cel.HasFormula, cel.Formula, "(typed)"))
                Next
            End If
        Next
    Next
    SKW_Status ""
    SKW_ReportFor "Book Formula Errors", n & " cell(s) show an error. Changes nothing.", Array("Sheet", "Cell", "Shows", "Formula"), rows, wb.Name
    SKX_BookFormulaErrors = n & " cell(s) with an error."
End Function

Public Function SKX_BookBrokenNames() As String
    Dim wb As Object, msg As String, rows As New Collection, nm As Object, rt As String, n As Long
    msg = StartBook("Broken names", wb)
    If Len(msg) > 0 Then SKX_BookBrokenNames = msg: Exit Function
    For Each nm In wb.Names
        rt = ""
        On Error Resume Next
        rt = nm.RefersTo
        On Error GoTo 0
        If InStr(rt, "#REF!") > 0 Then
            n = n + 1: rows.Add SKW_Row(nm.Name, "Points to #REF! (the cells it named were deleted)", rt)
        ElseIf InStr(rt, "[") > 0 Or InStr(rt, ":\") > 0 Or InStr(rt, "\\") > 0 Then
            n = n + 1: rows.Add SKW_Row(nm.Name, "Points to another file", rt)
        End If
    Next
    SKW_Status ""
    SKW_ReportFor "Book Broken Names", wb.Names.Count & " name(s); " & n & " broken or pointing at another file. Changes nothing.", Array("Name", "Finding", "Refers to"), rows, wb.Name
    SKX_BookBrokenNames = n & " broken name(s)."
End Function

Public Function SKX_BookExternalLinks() As String
    Dim wb As Object, msg As String, rows As New Collection, links As Variant, i As Long, ws As Object, r As Object, cel As Object
    Dim nLinks As Long, nCells As Long
    msg = StartBook("External links", wb)
    If Len(msg) > 0 Then SKX_BookExternalLinks = msg: Exit Function
    On Error Resume Next
    links = wb.LinkSources(1)   ' xlExcelLinks
    On Error GoTo 0
    If IsArray(links) Then
        For i = LBound(links) To UBound(links)
            nLinks = nLinks + 1
            rows.Add SKW_Row("Link", links(i), IIf(Len(Dir$(CStr(links(i)))) > 0, "file found", "file not found"), "")
        Next
    End If
    For Each ws In wb.Worksheets
        Set r = Nothing
        On Error Resume Next
        Set r = ws.UsedRange.SpecialCells(-4123)   ' formulas
        On Error GoTo 0
        If Not r Is Nothing Then
            For Each cel In r.Cells
                If InStr(cel.Formula, "[") > 0 Then
                    nCells = nCells + 1
                    If nCells <= 500 Then rows.Add SKW_Row("Cell", ws.Name & "!" & Addr(cel), "", cel.Formula)
                End If
            Next
        End If
    Next
    SKW_Status ""
    SKW_ReportFor "Book External Links", nLinks & " linked workbook(s), " & nCells & " cell(s) using them. Book Delivery Copy turns them into values. Changes nothing.", _
        Array("Kind", "Where", "Status", "Formula"), rows, wb.Name
    SKX_BookExternalLinks = nLinks & " linked workbook(s), " & nCells & " cell(s)."
End Function

Public Function SKX_BookHiddenContent() As String
    Dim wb As Object, msg As String, rows As New Collection, ws As Object, nm As Object, hr As Long, hc As Long, r As Object, nS As Long, nRC As Long, nN As Long
    msg = StartBook("Hidden content", wb)
    If Len(msg) > 0 Then SKX_BookHiddenContent = msg: Exit Function
    For Each ws In wb.Worksheets
        If ws.Visible = 0 Then nS = nS + 1: rows.Add SKW_Row(ws.Name, "Hidden sheet", "Right-click a sheet tab > Unhide shows it")
        If ws.Visible = 2 Then nS = nS + 1: rows.Add SKW_Row(ws.Name, "Very hidden sheet", "Only VBA can show it; it still travels with the file")
        hr = 0: hc = 0
        For Each r In ws.UsedRange.Rows
            If r.Hidden Then hr = hr + 1
        Next
        For Each r In ws.UsedRange.Columns
            If r.Hidden Then hc = hc + 1
        Next
        If hr + hc > 0 Then nRC = nRC + 1: rows.Add SKW_Row(ws.Name, "Hidden rows and columns", hr & " row(s), " & hc & " column(s) in the used range")
    Next
    For Each nm In wb.Names
        If Not nm.Visible Then nN = nN + 1: rows.Add SKW_Row(nm.Name, "Hidden name", nm.RefersTo)
    Next
    SKW_Status ""
    SKW_ReportFor "Book Hidden Content", "Hidden sheets " & nS & ", sheets with hidden rows or columns " & nRC & ", hidden names " & nN & ". Changes nothing.", _
        Array("Sheet or name", "Finding", "Detail"), rows, wb.Name
    SKX_BookHiddenContent = "Hidden sheets " & nS & ", sheets with hidden rows or columns " & nRC & ", hidden names " & nN & "."
End Function

Public Function SKX_BookLeftovers() As String
    Dim wb As Object, msg As String, rows As New Collection, ws As Object, c As Object, cel As Object, ph As Variant, nC As Long, nP As Long, k As Long, n As Long
    msg = StartBook("Workbook leftovers", wb)
    If Len(msg) > 0 Then SKX_BookLeftovers = msg: Exit Function
    For Each ws In wb.Worksheets
        For Each c In ws.Comments
            nC = nC + 1
            rows.Add SKW_Row(ws.Name, Addr(c.Parent), "Note", c.Text)
        Next
        On Error Resume Next
        n = 0: n = ws.CommentsThreaded.Count   ' read first: a failed loop bound under Resume Next can loop forever
        For k = 1 To n
            nC = nC + 1
            rows.Add SKW_Row(ws.Name, Addr(ws.CommentsThreaded(k).Parent), "Comment", ws.CommentsThreaded(k).Text)
        Next
        On Error GoTo 0
        For Each cel In TextCells(ws)
            For Each ph In SKW_Placeholders()
                If InStr(1, cel.Value, CStr(ph), vbTextCompare) > 0 Then
                    nP = nP + 1
                    rows.Add SKW_Row(ws.Name, Addr(cel), "Placeholder " & ph, cel.Value)
                    Exit For
                End If
            Next
        Next
    Next
    SKW_Status ""
    SKW_ReportFor "Book Leftovers", "Notes and comments " & nC & ", placeholders " & nP & ". Book Delivery Copy saves a copy without notes and comments. Changes nothing.", _
        Array("Sheet", "Cell", "Finding", "Text"), rows, wb.Name
    SKX_BookLeftovers = "Notes and comments " & nC & ", placeholders " & nP & "."
End Function

Public Function SKX_BookBannedPhrases() As String
    Dim wb As Object, msg As String, rows As New Collection, ws As Object, cel As Object, ru As Object, n As Long, t As String
    msg = StartBook("Workbook banned phrases", wb)
    If Len(msg) > 0 Then SKX_BookBannedPhrases = msg: Exit Function
    For Each ws In wb.Worksheets
        For Each cel In TextCells(ws)
            t = cel.Value
            For Each ru In SKW_BannedPhrases()
                If InStr(1, t, ru("phrase"), vbTextCompare) > 0 Then
                    n = n + 1
                    rows.Add SKW_Row(ws.Name, Addr(cel), ru("phrase"), IIf(ru.Exists("replacement"), ru("replacement"), ""), t)
                End If
            Next
        Next
    Next
    SKW_Status ""
    SKW_ReportFor "Book Banned Phrases", n & " finding(s) against " & SKW_BannedPhrases().Count & " banned phrase(s), in typed cell text. Changes nothing.", _
        Array("Sheet", "Cell", "Phrase", "Use instead", "Text"), rows, wb.Name
    SKX_BookBannedPhrases = n & " banned phrase finding(s)."
End Function

Public Function SKX_BookAcronymCheck() As String
    Dim wb As Object, msg As String, rows As New Collection, ws As Object, cel As Object, list As Object, info As Object, w As Variant, k As Variant, e As Variant, t As String
    msg = StartBook("Workbook acronyms", wb)
    If Len(msg) > 0 Then SKX_BookAcronymCheck = msg: Exit Function
    Set list = SKW_AcronymList()
    Set info = CreateObject("Scripting.Dictionary")
    For Each ws In wb.Worksheets
        For Each cel In TextCells(ws)
            t = cel.Value
            For Each w In SKX_Tokens(t)
                If Not info.Exists(w) Then info(w) = Array(0, ws.Name & "!" & Addr(cel), False)
                e = info(w)
                e(0) = e(0) + 1
                If InStr(t, "(" & w & ")") > 0 Then e(2) = True
                info(w) = e
            Next
        Next
    Next
    For Each k In info.Keys
        e = info(k)
        rows.Add SKW_Row(k, e(0), e(1), IIf(e(2), "Yes", "No"), IIf(list.Exists(k), "Yes", "No"), IIf(list.Exists(k), list(k), ""))
    Next
    SKW_Status ""
    SKW_ReportFor "Book Acronym Check (text only)", info.Count & " acronym(s) in typed cell text. Charts and pictures are not read. Changes nothing.", _
        Array("Acronym", "Uses", "First cell", "Spelled out somewhere", "On the acronym list", "Meaning"), rows, wb.Name
    SKX_BookAcronymCheck = info.Count & " acronym(s) (text only)."
End Function

Public Function SKX_Tokens(ByVal t As String) As Collection
    Dim c As New Collection, i As Long, ch As String, cur As String, j As Long, roman As Boolean
    t = t & " "
    For i = 1 To Len(t)
        ch = Mid$(t, i, 1)
        If ch Like "[A-Z0-9&]" Then
            cur = cur & ch
        Else
            If ch Like "[a-z]" Then
                cur = ""
                Do While i < Len(t) And Mid$(t, i + 1, 1) Like "[A-Za-z0-9&]"
                    i = i + 1
                Loop
            Else
                If Len(cur) >= 2 And Len(cur) <= 10 And cur Like "[A-Z]*" And cur Like "*[A-Z]*[A-Z]*" Then
                    roman = True
                    For j = 1 To Len(cur)
                        If InStr("IVXLCDM", Mid$(cur, j, 1)) = 0 Then roman = False: Exit For
                    Next
                    If Not roman Then c.Add cur
                End If
                cur = ""
            End If
        End If
    Next
    Set SKX_Tokens = c
End Function

Public Function SKX_BookFontAudit() As String
    Dim wb As Object, msg As String, rows As New Collection, ws As Object, cel As Object, r As Object, fonts As Object, allowed As Collection
    Dim nm As String, k As Variant, e As Variant, nBad As Long, n As Long, t As Variant
    msg = StartBook("Workbook fonts", wb)
    If Len(msg) > 0 Then SKX_BookFontAudit = msg: Exit Function
    Set allowed = SKW_ValAllowed()             ' 1.70.0 (E22)
    Set fonts = CreateObject("Scripting.Dictionary")
    For Each ws In wb.Worksheets
        For Each t In Array(2, -4123)   ' constants, formulas
            Set r = Nothing
            On Error Resume Next
            Set r = ws.UsedRange.SpecialCells(t)
            On Error GoTo 0
            If Not r Is Nothing Then
                For Each cel In r.Cells
                    n = n + 1
                    If n > MAXCELLS Then Exit For
                    nm = cel.Font.Name
                    If Len(nm) > 0 Then
                        If fonts.Exists(nm) Then
                            e = fonts(nm): e(0) = e(0) + 1: fonts(nm) = e
                        Else
                            fonts(nm) = Array(1, ws.Name & "!" & Addr(cel))
                        End If
                    End If
                Next
            End If
        Next
    Next
    For Each k In fonts.Keys
        e = fonts(k)
        If allowed.Count > 0 And Not SKW_InList(allowed, CStr(k)) Then
            nBad = nBad + 1
            rows.Add SKW_Row("Not allowed", k, e(0), e(1))
        Else
            rows.Add SKW_Row(IIf(allowed.Count > 0, "Allowed", "Used"), k, e(0), e(1))
        End If
    Next
    SKW_Status ""
    SKW_ReportFor "Book Font Audit", fonts.Count & " font(s) in filled cells, " & nBad & " not on the Fonts allowed list" & IIf(allowed.Count = 0, " (no Fonts allowed list, so none are flagged)", "") & _
        IIf(n > MAXCELLS, ". The first " & MAXCELLS & " cells were checked", "") & ". Changes nothing.", Array("Rule", "Font", "Cells", "First cell"), rows, wb.Name
    SKX_BookFontAudit = fonts.Count & " font(s) used, " & nBad & " not allowed."
End Function

Public Function SKX_BookMergedCells() As String
    Dim wb As Object, msg As String, rows As New Collection, ws As Object, cel As Object, seen As Object, n As Long, a As String, k As Long
    msg = StartBook("Merged cells", wb)
    If Len(msg) > 0 Then SKX_BookMergedCells = msg: Exit Function
    For Each ws In wb.Worksheets
        Set seen = CreateObject("Scripting.Dictionary")
        k = 0
        For Each cel In ws.UsedRange.Cells
            k = k + 1
            If k > MAXCELLS * 5 Then Exit For
            If cel.MergeCells Then
                a = cel.MergeArea.Address(False, False)
                If Not seen.Exists(a) Then
                    seen(a) = True
                    n = n + 1
                    If n <= 500 Then rows.Add SKW_Row(ws.Name, a, SKW_Excerpt(CStr(cel.MergeArea.Cells(1, 1).Text), 60))
                End If
            End If
        Next
    Next
    SKW_Status ""
    SKW_ReportFor "Book Merged Cells", n & " merged area(s). Center Across Selection gives the same look without merging. Changes nothing.", _
        Array("Sheet", "Merged area", "Text"), rows, wb.Name
    SKX_BookMergedCells = n & " merged area(s)."
End Function

Public Function SKX_BookDeliveryCopy(ByVal target As String) As String
    Dim wb As Object, c As Object, xl As Object, ws As Object, links As Variant, i As Long, n As Long, nC As Long, nL As Long, ext As String, alerts As Boolean
    Set SKW_LastReport = Nothing
    Set wb = SKX_Book()
    If wb Is Nothing Then SKX_BookDeliveryCopy = mWhy: Exit Function
    If Len(wb.Path) = 0 Then SKX_BookDeliveryCopy = "Save the workbook first, so the copy has a folder to go in.": Exit Function
    If LCase$(Left$(wb.FullName, 4)) = "http" Then SKX_BookDeliveryCopy = "The workbook is opened from the web. Open it from the synced folder (or save a local copy) first.": Exit Function
    ext = SKW_Ext(wb.Name)
    If Len(target) = 0 Then target = wb.Path & "\" & SKW_Stem(wb.Name) & " - delivery" & ext
    Set xl = wb.Application
    alerts = xl.DisplayAlerts
    On Error GoTo Fail
    SKW_Status "Making the delivery copy..."
    wb.SaveCopyAs target
    xl.DisplayAlerts = False
    Set c = xl.Workbooks.Open(FileName:=target, UpdateLinks:=0, ReadOnly:=False, AddToMru:=False)
    For Each ws In c.Worksheets
        nC = nC + ws.Comments.Count
        For i = ws.Comments.Count To 1 Step -1
            ws.Comments(i).Delete
        Next
        On Error Resume Next
        n = 0: n = ws.CommentsThreaded.Count   ' read first: a failed loop bound under Resume Next can loop forever
        For i = n To 1 Step -1
            ws.CommentsThreaded(i).Delete
            nC = nC + 1
        Next
        On Error GoTo Fail
    Next
    On Error Resume Next
    links = c.LinkSources(1)
    If IsArray(links) Then
        For i = LBound(links) To UBound(links)
            c.BreakLink links(i), 1
            nL = nL + 1
        Next
    End If
    c.RemoveDocumentInformation 99    ' xlRDIAll
    c.RemovePersonalInformation = True
    On Error GoTo Fail
    c.Save
    c.Close False
    xl.DisplayAlerts = alerts
    SKW_Status ""
    SKX_BookDeliveryCopy = "Saved a delivery copy: " & target & vbCr & "Taken out: " & nC & " note(s) and comment(s), " & nL & _
        " link(s) to other workbooks (now values), and the file's personal details. Hidden sheets stay: Book Hidden Content lists them. The open workbook is unchanged."
    Exit Function
Fail:
    SKX_BookDeliveryCopy = "The delivery copy could not be made: " & Err.Description
    On Error Resume Next
    If Not c Is Nothing Then c.Close False
    xl.DisplayAlerts = alerts
End Function

' ---------------------------------------------------------------------
' 1.71.0 (E28): slips a finished cost workbook hides, because no cell shows an error
' ---------------------------------------------------------------------
' A block's values as a two-way list, one cell or many.
Private Function Grid(ByVal rng As Object, ByVal r1c1 As Boolean) As Variant
    Dim g(1 To 1, 1 To 1) As Variant
    If rng.Cells.Count = 1 Then
        If r1c1 Then g(1, 1) = rng.FormulaR1C1 Else g(1, 1) = rng.Formula
        Grid = g
    ElseIf r1c1 Then
        Grid = rng.FormulaR1C1
    Else
        Grid = rng.Formula
    End If
End Function

Private Function IsF(ByVal v As Variant) As Boolean
    IsF = (Left$(CStr(v), 1) = "=")
End Function

' A number typed where the column's formula belongs, and a formula that reads an empty cell in an empty row or column.
Public Function SKX_BookFormulaSlips() As String
    Dim wb As Object, msg As String, rows As New Collection, ws As Object, u As Object, g As Variant, a1 As Variant, seen As Object
    Dim i As Long, j As Long, k As Long, up As Long, dn As Long, n As Long, nTyped As Long, nEmpty As Long, m As Object, f As String, why As String, looked As Long, part As Boolean
    msg = StartBook("Formula slips", wb)
    If Len(msg) > 0 Then SKX_BookFormulaSlips = msg: Exit Function
    Set seen = CreateObject("Scripting.Dictionary")
    For Each ws In wb.Worksheets
        Set u = ws.UsedRange
        If u.Rows.Count * CDbl(u.Columns.Count) > 200000 Then
            part = True
        Else
            g = Grid(u, True): a1 = Grid(u, False)
            For j = 1 To UBound(g, 2)
                For i = 1 To UBound(g, 1)
                    If IsF(g(i, j)) Then
                        looked = looked + 1
                        If looked <= MAXCELLS Then
                            f = SKW_TeRx("""[^""]*""").Replace(CStr(a1(i, j)), """""")
                            For Each m In SKW_TeRx("(^|[^A-Za-z0-9_.$:!'\]])(?:(?:'([^'\[\]]+)'|([A-Za-z_][A-Za-z0-9_.]*))!)?\$?([A-Z]{1,3})\$?([1-9]\d{0,6})(?![A-Za-z0-9_.:(!])").Execute(f)
                                why = EmptyPlace(wb, ws, m.SubMatches(1) & m.SubMatches(2), CStr(m.SubMatches(3)), CLng(m.SubMatches(4)), seen)
                                If Len(why) > 0 Then
                                    nEmpty = nEmpty + 1
                                    If nEmpty <= 500 Then rows.Add SKW_Row(ws.Name, Addr(u.Cells(i, j)), "Reads " & why, CStr(a1(i, j)))
                                End If
                            Next
                        End If
                    ElseIf Len(CStr(g(i, j))) > 0 And IsNumeric(g(i, j)) Then
                        up = 0: dn = 0
                        For k = i - 1 To 1 Step -1
                            If Not IsF(g(k, j)) Then Exit For
                            If g(k, j) <> g(i - 1, j) Then Exit For
                            up = up + 1
                        Next
                        If up > 0 Then
                            For k = i + 1 To UBound(g, 1)
                                If g(k, j) <> g(i - 1, j) Then Exit For
                                dn = dn + 1
                            Next
                        End If
                        If up >= 3 Or (up >= 1 And dn >= 1) Then
                            nTyped = nTyped + 1
                            If nTyped <= 500 Then rows.Add SKW_Row(ws.Name, Addr(u.Cells(i, j)), "A typed number where the cells beside it in the column hold one formula", CStr(a1(i, j)) & " (the cell above: " & CStr(a1(i - 1, j)) & ")")
                        End If
                    End If
                Next
            Next
        End If
    Next
    SKW_Status ""
    n = nTyped + nEmpty
    SKX_BookFormulaSlips = n & " slip(s): " & nTyped & " typed over a formula, " & nEmpty & " reading an empty place."
    SKW_ReportFor "Book Formula Slips", SKX_BookFormulaSlips & IIf(part Or looked > MAXCELLS, " Part of the workbook is too large and was not looked at.", "") & " Changes nothing.", _
        Array("Sheet", "Cell", "Finding", "Holds"), rows, wb.Name
End Function

' "Labor!Z99, which is empty in an empty column", or "" when the cell holds something or sits among things that do.
Private Function EmptyPlace(ByVal wb As Object, ByVal ws As Object, ByVal sheetName As String, ByVal col As String, ByVal row As Long, ByVal seen As Object) As String
    Dim t As Object, key As String, s As String
    key = LCase$(IIf(Len(sheetName) > 0, sheetName, ws.Name)) & "!" & col & row
    If seen.Exists(key) Then EmptyPlace = seen(key): Exit Function
    On Error Resume Next
    If Len(sheetName) > 0 Then Set t = wb.Worksheets(sheetName) Else Set t = ws
    If Not t Is Nothing Then
        If IsEmpty(t.Range(col & row).Value) And Err.Number = 0 Then
            If wb.Application.WorksheetFunction.CountA(t.Range(col & row).EntireColumn) = 0 Then
                s = "column"
            ElseIf wb.Application.WorksheetFunction.CountA(t.Range(col & row).EntireRow) = 0 Then
                s = "row"
            End If
            If Err.Number <> 0 Then s = ""
        End If
    End If
    Err.Clear
    On Error GoTo 0
    If Len(s) > 0 Then s = t.Name & "!" & col & row & ", an empty cell in an empty " & s
    seen(key) = s
    EmptyPlace = s
End Function

' The first row of a sheet with three or more words in it: its row number, and the words by column.
Private Function HeadRow(ByVal ws As Object, ByVal words As Object) As Long
    Dim i As Long, j As Long, t As String, u As Object
    Set u = ws.UsedRange
    For i = u.Row To u.Row + 29
        words.RemoveAll
        For j = u.Column To u.Column + 39
            t = LCase$(SKW_TeOneLine(ws.Cells(i, j).Text))
            If Len(t) > 0 And Not IsNumeric(t) Then words(t) = j
        Next
        If words.Count >= 3 Then HeadRow = i: Exit Function
    Next
    words.RemoveAll
End Function

' What stands under a heading, down to the end of the sheet: the word, and the cell it is in. One that comes again is "0002A (2)", so a
' row added twice is told from the form's one.
Private Function Under(ByVal ws As Object, ByVal head As Long, ByVal col As Long) As Object
    Dim d As Object, times As Object, i As Long, t As String, k As String
    Set d = CreateObject("Scripting.Dictionary"): Set times = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare: times.CompareMode = vbTextCompare
    For i = head + 1 To ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
        t = SKW_TeOneLine(ws.Cells(i, col).Text)
        If Len(t) > 0 Then
            times(t) = times(t) + 1
            ' the tab, which no label holds, tells it from a row that is really called "0002A (2)"; the report shows a space
            k = t: If times(t) > 1 Then k = t & vbTab & "(" & times(t) & ")"
            d(k) = Addr(ws.Cells(i, col))
        End If
        If d.Count >= MAXCELLS Then Exit For
    Next
    Set Under = d
End Function

' With the customer's blank form open in Excel too: the rows added to it and the rows missing from it, by the first column.
Public Function SKX_BookAgainstForm() As String
    Dim wb As Object, msg As String, rows As New Collection, o As Object, ws As Object, fs As Object, mine As Object, theirs As Object, k As Variant
    Dim h1 As Long, h2 As Long, same As Long, c1 As Long, c2 As Long, a As Object, b As Object, n As Long, nSheets As Long, form As String
    msg = StartBook("Rows against the form", wb)
    If Len(msg) > 0 Then SKX_BookAgainstForm = msg: Exit Function
    Set mine = CreateObject("Scripting.Dictionary"): Set theirs = CreateObject("Scripting.Dictionary")
    For Each o In wb.Application.Workbooks
        If o.Name <> wb.Name Then
            For Each ws In wb.Worksheets
                Set fs = Nothing
                On Error Resume Next
                Set fs = o.Worksheets(ws.Name)
                On Error GoTo 0
                If Not fs Is Nothing Then
                    h1 = HeadRow(ws, mine): h2 = HeadRow(fs, theirs)
                    same = 0: c1 = 0
                    For Each k In theirs.Keys
                        If mine.Exists(k) Then
                            same = same + 1
                            If c1 = 0 Then c1 = mine(k): c2 = theirs(k)
                        End If
                    Next
                    ' The form is the emptier of the two.
                    If same >= 3 And wb.Application.WorksheetFunction.CountA(fs.UsedRange) < wb.Application.WorksheetFunction.CountA(ws.UsedRange) Then
                        Set a = Under(ws, h1, c1): Set b = Under(fs, h2, c2)
                        If b.Count >= 2 Then
                            nSheets = nSheets + 1
                            If InStr(1, ", " & form & ", ", ", " & o.Name & ", ", vbTextCompare) = 0 Then form = form & IIf(Len(form) > 0, ", ", "") & o.Name
                            For Each k In a.Keys
                                If Not b.Exists(k) Then n = n + 1: rows.Add SKW_Row(ws.Name, a(k), "Not on the customer's form", Replace(k, vbTab, " "), o.Name)
                            Next
                            For Each k In b.Keys
                                If Not a.Exists(k) Then n = n + 1: rows.Add SKW_Row(ws.Name, b(k), "On the customer's form, missing here", Replace(k, vbTab, " "), o.Name)
                            Next
                        End If
                    End If
                End If
            Next
        End If
    Next
    SKW_Status ""
    If nSheets = 0 Then
        SKX_BookAgainstForm = "Not compared: open the customer's blank form in Excel beside this workbook to compare their rows."
        Exit Function
    End If
    SKX_BookAgainstForm = n & " row(s) differ from " & form & "."
    SKW_ReportFor "Book Rows Against the Form", SKX_BookAgainstForm & " Compared by the first column both sheets have. Changes nothing.", Array("Sheet", "Cell", "Finding", "Row", "Form"), rows, wb.Name
End Function

' ---------------------------------------------------------------------
' Every workbook check in one run and one report (1.7.0).
' ---------------------------------------------------------------------
Public Function SKX_BookCheck() As String
    Dim wb As Object
    Set SKW_LastReport = Nothing
    Set wb = SKX_Book()
    If wb Is Nothing Then SKX_BookCheck = mWhy: Exit Function
    SKX_BookCheck = SKW_RunSet("Book Check", wb.Name, Array( _
        "SKX_BookFormulaErrors|Formula errors", "SKX_BookBrokenNames|Broken names", "SKX_BookExternalLinks|Links to other files", _
        "SKX_BookHiddenContent|Hidden content", "SKX_BookLeftovers|Leftovers", "SKX_BookBannedPhrases|Banned phrases", _
        "SKX_BookAcronymCheck|Acronyms", "SKX_BookFontAudit|Fonts", "SKX_BookMergedCells|Merged cells", _
        "SKX_BookFormulaSlips|Formula slips", "SKX_BookAgainstForm|Rows against the form"), True)
End Function
