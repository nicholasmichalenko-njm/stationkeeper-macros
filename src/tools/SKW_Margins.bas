Attribute VB_Name = "SKW_Margins"
' =====================================================================
' Stationkeeper Tools: Content Past the Margins (1.64.0, WM-5 of "His own macros, sorted" on
' claude/stationkeeper-technical-editing-direction.md; his card of 2026-12-23 21:20 MT, "Build all ten, in order").
'   ContentPastMargins   report: tables, pictures, shapes and text that reach past the left or right margin, by how much,
'              and the pages larger than a letter page (11 x 17 and the like). Changes nothing.
' =====================================================================
Option Explicit

Private Const SLACK As Double = 2                ' points; less than this is rounding

Private Function Inch(ByVal pts As Double) As String
    Inch = Format$(pts / 72, "0.00") & " in"
End Function

Private Function TextWidth(ByVal ps As Object) As Double
    TextWidth = ps.PageWidth - ps.LeftMargin - ps.RightMargin
    On Error Resume Next
    TextWidth = TextWidth - ps.Gutter
End Function

' One column's width where the text runs in columns.
Private Function ColumnWidth(ByVal ps As Object) As Double
    ColumnWidth = TextWidth(ps)
    On Error Resume Next
    If ps.TextColumns.Count > 1 Then ColumnWidth = ps.TextColumns(1).Width
End Function

Private Function Past(ByVal leftBy As Double, ByVal rightBy As Double) As String
    If leftBy > SLACK Then Past = Inch(leftBy) & " past the left"
    If rightBy > SLACK Then Past = Past & IIf(Len(Past) > 0, ", ", "") & Inch(rightBy) & " past the right"
End Function

Private Sub TableEdges(ByVal t As Object, ByRef leftAt As Double, ByRef w As Double)
    Dim c As Object, row As Long, one As Double
    leftAt = 0: w = 0
    On Error Resume Next
    For Each c In t.Range.Cells
        If c.RowIndex <> row Then row = c.RowIndex: one = 0
        If c.Width < 9999 Then one = one + c.Width
        If one > w Then w = one
    Next
    leftAt = t.Rows.LeftIndent
    If leftAt > 9000 Or leftAt < -9000 Then leftAt = 0
    leftAt = leftAt - t.LeftPadding                 ' the edge stands outside the first cell's words
End Sub

Public Function SKW_ContentPastMargins() As String
    Dim d As Object, msg As String, rows As New Collection, t As Object, ps As Object, l As Double, w As Double, tw As Double, s As String, sh As Object, p As Object
    Dim nT As Long, nP As Long, nS As Long, nX As Long, nBig As Long, i As Long, r As Object, a As Double, b As Double, f As Object, wasSaved As Boolean
    Set SKW_LastReport = Nothing
    msg = SKW_Begin("Content past the margins", False)
    If Len(msg) > 0 Then SKW_ContentPastMargins = msg: Exit Function
    Set d = ActiveDocument
    wasSaved = d.Saved
    On Error GoTo Fail
    ' ---- pages larger than letter, a section at a time
    For i = 1 To d.Sections.Count
        Set ps = d.Sections(i).PageSetup
        If ps.PageWidth * ps.PageHeight > 612# * 1008# + 100 Then
            nBig = nBig + 1
            Set r = d.Sections(i).Range.Duplicate
            r.Collapse wdCollapseStart
            rows.Add SKW_Row(SKW_Page(r), "Large page", "Section " & i & " is " & Format$(ps.PageWidth / 72, "0.##") & " x " & Format$(ps.PageHeight / 72, "0.##") & " in", SKW_Excerpt(r.Paragraphs(1).Range.Text, 80))
        End If
    Next
    ' ---- tables
    SKW_Steps d.Tables.Count, "Table"
    For Each t In d.Tables
        SKW_Step
        Set ps = t.Range.Sections(1).PageSetup
        tw = ColumnWidth(ps)
        TableEdges t, l, w
        If t.Rows.Alignment = wdAlignRowCenter Then
            l = (tw - w) / 2
        ElseIf t.Rows.Alignment = wdAlignRowRight Then
            l = tw - w
        End If
        If l < 0 And l > -9 Then w = w + l: l = 0       ' Word's own overhang for the cells' padding is not a finding
        a = l + w - tw
        If a < 9 Then a = 0
        s = Past(-l, a)
        If Len(s) > 0 Then nT = nT + 1: rows.Add SKW_Row(SKW_Page(FirstOf(t.Range)), "Table", s, SKW_Excerpt(t.Range.Cells(1).Range.Text, 80))
    Next
    ' ---- pictures in the line
    SKW_Steps d.InlineShapes.Count, "Picture"
    For Each sh In d.InlineShapes
        SKW_Step
        If sh.Type <> 6 And sh.Type <> 9 Then           ' horizontal lines
            tw = ColumnWidth(sh.Range.Sections(1).PageSetup)
            If sh.Range.Information(wdWithInTable) Then
                On Error Resume Next
                w = sh.Range.Cells(1).Width
                If Err.Number = 0 And w > 0 And w < 9999 Then tw = w
                On Error GoTo Fail
            Else
                tw = tw - Indent(sh.Range.ParagraphFormat.LeftIndent)
            End If
            If sh.Width > tw + SLACK Then nP = nP + 1: rows.Add SKW_Row(SKW_Page(sh.Range), "Picture", Inch(sh.Width - tw) & " wider than its place", SKW_Excerpt(sh.Range.Paragraphs(1).Range.Text, 80))
        End If
    Next
    ' ---- floating shapes, by where they stand on the page
    SKW_Steps d.Shapes.Count, "Shape"
    For Each sh In d.Shapes
        SKW_Step
        If sh.Anchor.StoryType = wdMainTextStory Then
            Set ps = sh.Anchor.Sections(1).PageSetup
            tw = TextWidth(ps)
            If Side(sh, ps, a) Then
                s = Past(-a, a + sh.Width - tw)
                If Len(s) > 0 Then nS = nS + 1: rows.Add SKW_Row(SKW_Page(sh.Anchor), "Shape: " & sh.Name, s, SKW_Excerpt(sh.Anchor.Paragraphs(1).Range.Text, 80))
            End If
        End If
    Next
    ' ---- text hung past a margin by its indents
    SKW_Steps d.Paragraphs.Count, "Paragraph"
    For Each p In d.Paragraphs
        SKW_Step
        Set f = p.Format
        a = Indent(f.LeftIndent): b = Indent(f.RightIndent)
        If Indent(f.FirstLineIndent) < 0 Then a = a + Indent(f.FirstLineIndent)
        If a < -SLACK Or b < -SLACK Then
            If Not p.Range.Information(wdWithInTable) And Len(SKW_TeOneLine(p.Range.Text)) > 0 Then
                nX = nX + 1
                If nX <= 300 Then rows.Add SKW_Row(SKW_Page(FirstOf(p.Range)), "Text", Past(-a, -b), SKW_Excerpt(p.Range.Text, 80))
            End If
        End If
    Next
    If wasSaved And Not d.Saved Then d.Saved = True
    SKW_Finish
    msg = "Tables " & nT & ", pictures " & nP & ", shapes " & nS & ", paragraphs " & nX & IIf(nX > 300, " (the first 300 are listed)", "") & ", sections on large pages " & nBig & "."
    SKW_Report "Content Past the Margins", msg & " Left and right margins only. Fit All Tables narrows the tables. Changes nothing.", Array("Page", "What", "How far", "Text"), rows
    SKW_ContentPastMargins = msg
    Exit Function
Fail:
    msg = Err.Description
    SKW_Finish
    SKW_ContentPastMargins = "Word could not finish the check (" & msg & "). Nothing was changed."
End Function

Private Function Indent(ByVal v As Double) As Double
    If v < 9000 And v > -9000 Then Indent = v
End Function

Private Function FirstOf(ByVal r As Object) As Object
    Dim x As Object
    Set x = r.Duplicate
    x.Collapse wdCollapseStart
    Set FirstOf = x
End Function

' A floating shape's left edge from the left margin; False when Word does not say where it is (it stands on a character).
Private Function Side(ByVal sh As Object, ByVal ps As Object, ByRef at As Double) As Boolean
    Dim v As Double, from As Double, room As Double
    On Error GoTo Out
    v = sh.Left
    Select Case sh.RelativeHorizontalPosition
        Case wdRelativeHorizontalPositionMargin, wdRelativeHorizontalPositionColumn: from = 0: room = TextWidth(ps)
        Case wdRelativeHorizontalPositionPage: from = -ps.LeftMargin: room = ps.PageWidth
        Case Else: Exit Function
    End Select
    Select Case v
        Case wdShapeCenter: v = (room - sh.Width) / 2
        Case wdShapeRight: v = room - sh.Width
        Case wdShapeLeft: v = 0
        Case Is < -9000: Exit Function
    End Select
    at = from + v
    Side = True
Out:
End Function

' Lists what reaches past the left or right margin (tables, pictures, shapes and hung text) and by how much, and the pages larger than a letter page, such as 11 x 17. Changes nothing.
Public Sub ContentPastMargins()
    SKW_Show SKW_ContentPastMargins()
End Sub
