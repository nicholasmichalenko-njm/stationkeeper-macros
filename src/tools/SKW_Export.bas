Attribute VB_Name = "SKW_Export"
' =====================================================================
' Stationkeeper Tools: Export Comments and Changes (1.64.0, WM-5 of "His own macros, sorted" on
' claude/stationkeeper-technical-editing-direction.md; his card of 2026-12-23 21:20 MT, "Build all ten, in order").
'   ExportCommentsAndChanges  opens a window: pick the comments or tracked changes of the open document, or the comments or
'              speaker notes of the deck open in PowerPoint; everyone's or one reviewer's; to an Excel workbook or a Word
'              table; with or without page and line numbers. The new file opens unsaved, so where it goes is up to the person.
' Every word is written in full. The document and the deck are only read.
' The window (frmSKWExport) calls the functions here; the tests call them too.
' =====================================================================
Option Explicit

Public Const SKW_EX_KINDS As String = "comments=Comments in this document|changes=Tracked changes in this document|deck=Comments in the open deck|notes=Speaker notes in the open deck"

Private mDoc As Object             ' the document; Nothing when none is open
Private mSrc As String             ' the name of the file read last

Public Function SKW_ExOpen()        ' a function, so Word and the menu do not list it as a macro
    Set mDoc = Nothing
    If Documents.Count > 0 Then Set mDoc = ActiveDocument
End Function

Private Function DocThere() As String
    Dim s As String
    If mDoc Is Nothing Then DocThere = "Open a document first.": Exit Function
    On Error Resume Next
    s = mDoc.FullName
    If Err.Number <> 0 Then DocThere = "The document this window was opened for is closed. Close this window and open it again."
End Function

Private Function Clean(ByVal s As String) As String
    s = Replace(Replace(Replace(s, vbCrLf, vbLf), vbCr, vbLf), Chr$(11), vbLf)
    s = Replace(Replace(s, Chr$(12), vbLf), Chr$(7), " ")
    Clean = SKW_TeRx("[\x00-\x08\x0E-\x1F]").Replace(s, "")
    Clean = Trim$(Clean)
    Do While Right$(Clean, 1) = vbLf
        Clean = Trim$(Left$(Clean, Len(Clean) - 1))
    Loop
End Function

Private Function DayOf(ByVal x As Object) As String
    On Error Resume Next
    DayOf = Format$(x.Date, "yyyy-mm-dd hh:nn")
End Function

Private Function When(ByVal c As Object) As String
    On Error Resume Next
    When = Format$(c.DateTime, "yyyy-mm-dd hh:nn")
End Function

Private Function LineOf(ByVal r As Object) As String
    Dim x As Object, n As Long
    On Error Resume Next
    Set x = r.Duplicate
    x.Collapse wdCollapseStart
    n = x.Information(wdFirstCharacterLineNumber)
    If n > 0 Then LineOf = CStr(n)
End Function

Private Function PageOf(ByVal r As Object) As String
    Dim x As Object
    Set x = r.Duplicate
    x.Collapse wdCollapseStart
    PageOf = SKW_Page(x)
End Function

Private Function ReplyTo(ByVal c As Object) As String
    On Error Resume Next
    ReplyTo = c.Ancestor.Author
End Function

Private Function ChangeName(ByVal t As Long) As String
    Select Case t
        Case wdRevisionInsert: ChangeName = "Added"
        Case wdRevisionDelete: ChangeName = "Deleted"
        Case wdRevisionMovedFrom: ChangeName = "Moved from here"
        Case wdRevisionMovedTo: ChangeName = "Moved to here"
        Case wdRevisionProperty, wdRevisionParagraphProperty, wdRevisionStyle, wdRevisionStyleDefinition, wdRevisionSectionProperty, wdRevisionTableProperty, wdRevisionParagraphNumber
            ChangeName = "Formatting"
        Case wdRevisionCellInsertion: ChangeName = "Cell added"
        Case wdRevisionCellDeletion: ChangeName = "Cell deleted"
        Case Else: ChangeName = "Other change"
    End Select
End Function

' The column heads for a kind, split by a bar.
Public Function SKW_ExCols(ByVal kind As String, ByVal places As Boolean) As String
    Select Case kind
        Case "comments": SKW_ExCols = "No.|" & IIf(places, "Page|Line|", "") & "Reviewer|Date|State|Reply to|Words commented on|Comment"
        Case "changes": SKW_ExCols = "No.|" & IIf(places, "Page|Line|", "") & "Part|Reviewer|Date|Change|Words"
        Case "deck": SKW_ExCols = "No.|Slide|Slide title|Reviewer|Date|Reply to|Comment"
        Case "notes": SKW_ExCols = "No.|Slide|Slide title|Speaker notes"
    End Select
End Function

' Every row of a kind, for one reviewer or everyone (""). bad: why there is nothing to read. people: every reviewer's name.
Public Function SKW_ExRead(ByVal kind As String, ByVal who As String, ByVal places As Boolean, ByRef bad As String, ByVal people As Object) As Collection
    Dim out As New Collection, c As Object, st As Object, rv As Object, p As Object, sld As Object, k As Object, t As String, v As Variant, wasSaved As Boolean
    Set SKW_ExRead = out
    bad = ""
    If kind = "comments" Or kind = "changes" Then
        bad = DocThere()
        If Len(bad) > 0 Then Exit Function
        mSrc = mDoc.Name
        wasSaved = mDoc.Saved
        bad = SKW_Begin("Export Comments and Changes", False)
        If Len(bad) > 0 Then Exit Function
        On Error GoTo Fail
    Else
        Set p = SKP_Deck.SKP_Deck()
        If p Is Nothing Then bad = SKP_Why(): Exit Function
        mSrc = p.Name
    End If
    Select Case kind
        Case "comments"
            For Each c In mDoc.Comments
                SKW_Pulse
                people(c.Author) = 1
                If Len(who) = 0 Or c.Author = who Then
                    If places Then
                        v = SKW_Row(out.Count + 1, PageOf(c.Scope), LineOf(c.Scope), c.Author, DayOf(c), IIf(c.Done, "Resolved", "Open"), ReplyTo(c), Clean(c.Scope.Text), Clean(c.Range.Text))
                    Else
                        v = SKW_Row(out.Count + 1, c.Author, DayOf(c), IIf(c.Done, "Resolved", "Open"), ReplyTo(c), Clean(c.Scope.Text), Clean(c.Range.Text))
                    End If
                    out.Add v
                End If
            Next
        Case "changes"
            For Each st In SKW_Stories(mDoc)
                If st.StoryType <> wdCommentsStory Then
                    For Each rv In st.Revisions
                        SKW_Pulse
                        people(rv.Author) = 1
                        If Len(who) = 0 Or rv.Author = who Then
                            t = ChangeName(rv.Type)
                            If places Then
                                v = SKW_Row(out.Count + 1, PageOf(rv.Range), LineOf(rv.Range), SKW_StoryName(st.StoryType), rv.Author, DayOf(rv), t, Clean(rv.Range.Text))
                            Else
                                v = SKW_Row(out.Count + 1, SKW_StoryName(st.StoryType), rv.Author, DayOf(rv), t, Clean(rv.Range.Text))
                            End If
                            out.Add v
                        End If
                    Next
                End If
            Next
        Case "deck"
            For Each sld In p.Slides
                For Each c In sld.Comments
                    DeckRow out, sld, c, "", who, people
                    For Each k In RepliesOf(c)
                        DeckRow out, sld, k, c.Author, who, people
                    Next
                Next
            Next
        Case "notes"
            For Each sld In p.Slides
                t = Clean(SKP_NotesText(sld))
                If Len(t) > 0 Then out.Add SKW_Row(out.Count + 1, sld.SlideIndex, SKP_SlideTitleOf(sld), t)
            Next
    End Select
    If kind = "comments" Or kind = "changes" Then
        If wasSaved And Not mDoc.Saved Then mDoc.Saved = True
        SKW_Finish
    End If
    Exit Function
Fail:
    bad = "Word could not finish reading (" & Err.Description & ")."
    SKW_Finish
End Function

Private Function RepliesOf(ByVal c As Object) As Collection
    Dim out As New Collection, k As Object, n As Long, i As Long
    On Error Resume Next                    ' older PowerPoint has no replies
    n = c.Replies.Count
    For i = 1 To n
        out.Add c.Replies(i)
    Next
    Set RepliesOf = out
End Function

Private Sub DeckRow(ByVal out As Collection, ByVal sld As Object, ByVal c As Object, ByVal replyFor As String, ByVal who As String, ByVal people As Object)
    people(c.Author) = 1
    If Len(who) = 0 Or c.Author = who Then out.Add SKW_Row(out.Count + 1, sld.SlideIndex, SKP_SlideTitleOf(sld), c.Author, When(c), replyFor, Clean(c.Text))
End Sub

Public Function SKW_ExTitle(ByVal kind As String) As String
    Select Case kind
        Case "comments", "deck": SKW_ExTitle = "Comments"
        Case "changes": SKW_ExTitle = "Tracked Changes"
        Case "notes": SKW_ExTitle = "Speaker Notes"
    End Select
End Function

' where: "excel" or "word". Returns what to tell.
Public Function SKW_ExRun(ByVal kind As String, ByVal who As String, ByVal places As Boolean, ByVal where As String) As String
    Dim rows As Collection, bad As String
    Set rows = SKW_ExRead(kind, who, places, bad, CreateObject("Scripting.Dictionary"))
    If Len(bad) > 0 Then SKW_ExRun = bad: Exit Function
    If rows.Count = 0 Then SKW_ExRun = "There is nothing to export.": Exit Function
    If where = "excel" Then bad = ToExcel(kind, places, rows) Else bad = ToWord(kind, who, places, rows)
    If Len(bad) > 0 Then SKW_ExRun = bad: Exit Function
    SKW_ExRun = Format$(rows.Count, "#,##0") & IIf(rows.Count = 1, " row", " rows") & " written to a new " & IIf(where = "excel", "Excel workbook", "Word document") & ". It is open and not saved yet: save it where you want it."
End Function

Private Function ToExcel(ByVal kind As String, ByVal places As Boolean, ByVal rows As Collection) As String
    Dim xl As Object, wb As Object, ws As Object, h As Variant, a() As Variant, r As Variant, i As Long, j As Long, n As Long, s As String, last As String, cut As Long
    h = Split(SKW_ExCols(kind, places), "|")
    n = UBound(h) + 1
    ReDim a(1 To rows.Count + 1, 1 To n)
    For j = 1 To n
        a(1, j) = h(j - 1)
    Next
    i = 1
    For Each r In rows
        i = i + 1
        For j = 1 To n
            If VarType(r(j - 1)) = vbString Then
                s = r(j - 1)
                If Len(s) > 32000 Then s = Left$(s, 32000) & " (cut here: longer than an Excel cell holds)": cut = cut + 1
                If Len(s) > 0 And InStr("=+-@'", Left$(s, 1)) > 0 Then s = "'" & s      ' words, never a formula
                If h(j - 1) = "Date" And Len(s) > 0 Then s = "'" & s
                a(i, j) = s
            Else
                a(i, j) = r(j - 1)
            End If
        Next
    Next
    On Error GoTo Fail
    Set xl = CreateObject("Excel.Application")
    Set wb = xl.Workbooks.Add
    Set ws = wb.Worksheets(1)
    ws.Name = SKW_ExTitle(kind)
    ' A cell at a time only where a cell is long: Excel refuses an array that holds one over 8,000 letters.
    For i = 1 To rows.Count + 1
        For j = 1 To n
            If Len(a(i, j)) > 8000 Then
                ws.Cells(i, j).Value = a(i, j)
                a(i, j) = ""
                last = last & "|" & i & "," & j
            End If
        Next
    Next
    If Len(last) = 0 Then
        ws.Range(ws.Cells(1, 1), ws.Cells(rows.Count + 1, n)).Value = a
    Else
        For i = 1 To rows.Count + 1
            For j = 1 To n
                If InStr(last & "|", "|" & i & "," & j & "|") = 0 Then ws.Cells(i, j).Value = a(i, j)
            Next
        Next
    End If
    ws.Rows(1).Font.Bold = True
    For j = 1 To n
        Select Case h(j - 1)
            Case "Comment", "Words", "Words commented on", "Speaker notes": ws.Columns(j).ColumnWidth = 60: ws.Columns(j).WrapText = True
            Case "Slide title": ws.Columns(j).ColumnWidth = 34: ws.Columns(j).WrapText = True
            Case "Reviewer", "Reply to", "Date", "Change": ws.Columns(j).ColumnWidth = 18
            Case Else: ws.Columns(j).ColumnWidth = 9
        End Select
    Next
    ws.Range(ws.Cells(1, 1), ws.Cells(rows.Count + 1, n)).VerticalAlignment = -4160      ' top
    ws.Range(ws.Cells(1, 1), ws.Cells(rows.Count + 1, n)).AutoFilter
    xl.Visible = True
    xl.UserControl = True
    Exit Function
Fail:
    ToExcel = "Excel stopped (" & Err.Description & "). Nothing was exported; try a Word table instead."
    On Error Resume Next
    wb.Close False
    xl.Quit
End Function

' Written as a page and opened as a new document, as every report is, so the checked document's Undo list stays its own.
Private Function ToWord(ByVal kind As String, ByVal who As String, ByVal places As Boolean, ByVal rows As Collection) As String
    Dim h As String, v As Variant, r As Variant, i As Long, parts() As String, n As Long, one As String, tmp As String, d As Object
    h = "<html><head><meta charset=""utf-8""><style>@page Section1{size:11in 8.5in;mso-page-orientation:landscape;margin:.7in}div.Section1{page:Section1}" & _
        "body{font-family:Calibri,sans-serif;font-size:10pt}h1{font-size:16pt}table{border-collapse:collapse;width:100%}" & _
        "th,td{border:1px solid #999;padding:2pt 4pt;vertical-align:top;font-size:9pt}th{background:#DDEBF7;text-align:left}</style></head><body><div class=""Section1"">" & _
        "<h1>" & SKW_Html(SKW_ExTitle(kind)) & "</h1><p>File: " & SKW_Html(mSrc) & " &nbsp; " & Format$(Now, "yyyy-mm-dd hh:nn") & _
        IIf(Len(who) > 0, " &nbsp; Reviewer: " & SKW_Html(who), "") & "</p><table><thead><tr>"
    For Each v In Split(SKW_ExCols(kind, places), "|")
        h = h & "<th>" & SKW_Html(CStr(v)) & "</th>"
    Next
    h = h & "</tr></thead><tbody>"
    ReDim parts(1 To rows.Count)
    For Each r In rows
        n = n + 1
        one = "<tr>"
        For i = LBound(r) To UBound(r)
            one = one & "<td>" & Replace(SKW_Html(CStr(r(i))), vbLf, "<br>") & "</td>"
        Next
        parts(n) = one & "</tr>"
    Next
    h = h & Join(parts, "") & "</tbody></table></div></body></html>"
    tmp = Environ$("TEMP") & "\Stationkeeper export " & Format$(Now, "hhnnss") & Int(Rnd() * 10000) & ".htm"
    On Error GoTo Fail
    SKW_WriteUtf8 tmp, h
    Set d = Documents.Add(Template:=tmp, Visible:=Not SKW_IsQuiet())
    On Error Resume Next
    d.Tables(1).Rows(1).HeadingFormat = True
    Kill tmp
    Exit Function
Fail:
    ToWord = "Word could not write the table (" & Err.Description & ")."
    On Error Resume Next
    Kill tmp
End Function

' ---------------------------------------------------------------------
' The tool
' ---------------------------------------------------------------------

' Writes the comments or tracked changes of the open document, or the comments or speaker notes of the deck open in PowerPoint, to a new Excel workbook or Word table: everyone's or one reviewer's, with page and line numbers if you want them. The document and deck are only read.
Public Sub ExportCommentsAndChanges()
    If SKW_IsQuiet() Then Exit Sub
    SKW_ExOpen
    frmSKWExport.Show vbModeless
End Sub
