Attribute VB_Name = "SKW_FixTable"
' =====================================================================
' Stationkeeper Tools: Fix This Table (1.66.0, open item 269, QP-4).
'   FixThisTable      opens a window beside the document: the table at the cursor takes the look of one of the effort's
'                     table Quick Parts. Its words, merged cells, lists, pictures and bold or italic words stay.
' The designs come from the effort's template, read by the Stationkeeper app (SKW_Designs). No Word table style is used or
' asked for (his words 2026-12-23 22:13 MT: "We can't use the word table styles").
' A table remembers its design by a hidden bookmark in its first cell, _SKP_<part>_<look>, the one a table placed from the
' Quick Part brings. A table without one is asked about, never guessed at for the every-table fix.
' The window (frmSKWFixTable) calls the functions here; the tests call them too.
' =====================================================================
Option Explicit

Private Const MARK As String = "_SKP_"
Private Const MIXED As Long = 9999999
Private Const AUTO_COLOR As Long = -16777216

' Gives the table at the cursor the look of one of the effort's table Quick Parts: rows, fonts, fills, lines, widths and the caption's number. Words and merged cells stay. It can also fix every table, in a copy.
Public Sub FixThisTable()
    If SKW_IsQuiet() Then Exit Sub
    If Documents.Count = 0 Then SKW_Say "Open a document first.": Exit Sub
    frmSKWFixTable.Show vbModeless
End Sub

' ---------------------------------------------------------------------
' Which design a table has
' ---------------------------------------------------------------------
' part and look of a bookmark's name, or False when it is not one of ours.
Public Function SKW_PartMark(ByVal nm As String, ByRef part As String, ByRef look As String) As Boolean
    Dim a As Variant
    If Left$(nm, Len(MARK)) <> MARK Then Exit Function
    a = Split(Mid$(nm, Len(MARK) + 1), "_")
    If UBound(a) < 1 Then Exit Function
    If Len(a(0)) <> 8 Or Len(a(1)) <> 8 Then Exit Function
    part = LCase$(a(0)): look = LCase$(a(1))
    SKW_PartMark = True
End Function

' Puts part's mark at a place, under a name the document does not use yet. r: collapsed in a table, the whole part elsewhere.
Public Sub SKW_PutPartMark(ByVal d As Object, ByVal r As Object, ByVal part As String, ByVal look As String)
    Dim nm As String, n As Long, sh As Boolean
    nm = MARK & part & "_" & look
    n = 1
    sh = d.Bookmarks.ShowHidden
    d.Bookmarks.ShowHidden = True
    Do While d.Bookmarks.Exists(nm)
        n = n + 1
        nm = MARK & part & "_" & look & "_" & n
    Loop
    d.Bookmarks.Add nm, r
    d.Bookmarks.ShowHidden = sh
End Sub

' The mark in a range: part and look, or False. drop: takes every one out.
Public Function SKW_MarkIn(ByVal d As Object, ByVal r As Object, ByRef part As String, ByRef look As String, Optional ByVal drop As Boolean = False) As Boolean
    Dim b As Object, sh As Boolean, names As New Collection, v As Variant, p As String, k As String
    sh = d.Bookmarks.ShowHidden
    d.Bookmarks.ShowHidden = True
    For Each b In r.Bookmarks
        If SKW_PartMark(b.Name, p, k) Then
            If Not SKW_MarkIn Then part = p: look = k: SKW_MarkIn = True
            names.Add b.Name
        End If
    Next
    If drop Then
        For Each v In names
            If d.Bookmarks.Exists(CStr(v)) Then d.Bookmarks(CStr(v)).Delete
        Next
    End If
    d.Bookmarks.ShowHidden = sh
End Function

Public Function SKW_DesignOf(ByVal part As String) As Object
    Dim z As Object
    For Each z In SKW_DesignRows("table_designs")
        If LCase$(z("part")) = LCase$(part) Then Set SKW_DesignOf = z: Exit Function
    Next
End Function

' ---------------------------------------------------------------------
' What a table's rows are
' ---------------------------------------------------------------------
Private Function CellText(ByVal c As Object) As String
    Dim s As String
    s = c.Range.Text
    If Len(s) >= 2 Then s = Left$(s, Len(s) - 2) Else s = ""
    CellText = s
End Function

Private Function Rx(ByVal pat As String, ByVal s As String) As Boolean
    Static re As Object
    If re Is Nothing Then Set re = CreateObject("VBScript.RegExp"): re.IgnoreCase = True
    re.Pattern = pat
    Rx = re.Test(s)
End Function

' Reads a table: rows, columns, the cells of each row, and what row 1 is. Merged cells are read as they are.
'   n, cols          rows and columns
'   cells(r)         a Collection of the row's own cells
'   last(r)          the column its last cell stands in
'   words(r)         its first cell's text
'   first            "caption", "header", or "" when it can't be told: one cell across, with no sign of a caption
'   heads            how many header rows are marked or styled as such, 0 when nothing says
Public Function SKW_TableRead(ByVal t As Object) As Object
    Dim res As Object, c As Object, r As Long, n As Long, cols As Long, lvl As Long, f As Object, s As String, sty As String, k As Long
    Dim cells As Object, last As Object, words As Object, start As Long
    Set res = CreateObject("Scripting.Dictionary")
    Set cells = CreateObject("Scripting.Dictionary"): Set last = CreateObject("Scripting.Dictionary"): Set words = CreateObject("Scripting.Dictionary")
    lvl = t.NestingLevel
    For Each c In t.Range.Cells
        If c.NestingLevel = lvl Then
            k = k + 1
            If k Mod 200 = 0 Then SKW_Pulse
            r = c.RowIndex
            If Not cells.Exists(r) Then cells.Add r, New Collection: words(r) = CellText(c)
            cells(r).Add c
            last(r) = c.ColumnIndex
            If r > n Then n = r
            If c.ColumnIndex > cols Then cols = c.ColumnIndex
        End If
    Next
    res("n") = n: res("cols") = cols: Set res("cells") = cells: Set res("last") = last: Set res("words") = words
    res("first") = "header"
    If n > 0 Then
        Set c = cells(1)(1)
        s = Trim$(words(1))
        sty = LCase$(SKW_ParaStyleName(c.Range.Paragraphs(1).Range))
        If RowEmptyAfterFirst(cells(1)) Then
            For Each f In c.Range.Fields
                If f.Type = wdFieldSequence Then res("first") = "caption"
            Next
            If InStr(sty, "caption") > 0 Or Rx("^\s*(table|figure|exhibit)\b[\s\xA0]*[\dA-Z]?[\dA-Z.\-\u2011\u2013]*[\d]", s) Then res("first") = "caption"
            If res("first") = "header" And cells(1).Count = 1 And cols > 1 And InStr(sty, "head") = 0 Then res("first") = ""
        End If
    End If
    start = IIf(res("first") = "header", 1, 2)
    k = 0
    For r = start To n
        If Not cells.Exists(r) Then Exit For
        sty = LCase$(SKW_ParaStyleName(cells(r)(1).Range.Paragraphs(1).Range))
        If Not (RowRepeats(cells(r)(1)) Or InStr(sty, "head") > 0) Then Exit For
        k = k + 1
    Next
    If k >= n Then k = 0
    res("heads") = k
    Set SKW_TableRead = res
End Function

Private Function RowEmptyAfterFirst(ByVal cs As Collection) As Boolean
    Dim i As Long
    For i = 2 To cs.Count
        If Len(Trim$(Replace(CellText(cs(i)), vbCr, ""))) > 0 Then Exit Function
    Next
    RowEmptyAfterFirst = True
End Function

Private Function RowRepeats(ByVal c As Object) As Boolean
    On Error Resume Next
    RowRepeats = (c.Range.Rows.HeadingFormat = True)
End Function

Private Function DesignRow(ByVal z As Object, ByVal role As String) As Object
    Dim x As Object
    For Each x In z("rows")
        If x("role") = role Then Set DesignRow = x: Exit Function
    Next
End Function

Public Function SKW_DesignHeads(ByVal z As Object) As Long
    Dim x As Object
    For Each x In z("rows")
        If x("role") = "header" Then SKW_DesignHeads = SKW_DesignHeads + 1
    Next
End Function

' Every row's role: caption, header1.., body, band, total, note, or "part" for one cell across the body, which keeps its style.
Public Function SKW_TableRolesFor(ByVal rd As Object, ByVal z As Object, ByVal first As String, ByVal heads As Long) As Variant
    Dim a() As String, r As Long, k As Long, body As Long, hasBand As Boolean, w As String
    ReDim a(1 To rd("n"))
    hasBand = Not DesignRow(z, "band") Is Nothing
    r = 1
    If first = "caption" Then a(1) = "caption": r = 2
    For k = 1 To heads
        If r <= rd("n") Then a(r) = "header" & k: r = r + 1
    Next
    For r = r To rd("n")
        If rd("cells").Exists(r) Then
            w = SKW_TeOneLine(rd("words")(r))
            If r = rd("n") And Rx("^((sub|grand)[ \-]?)?total", w) Then
                a(r) = "total"
            ElseIf r = rd("n") And rd("cells")(r).Count = 1 And Rx("^(notes?|sources?|legend)\b", w) Then
                a(r) = "note"
            ElseIf rd("cells")(r).Count = 1 And rd("cols") > 1 And rd("last")(r) = 1 Then
                a(r) = "part": body = 0
            Else
                body = body + 1
                a(r) = IIf(hasBand And body Mod 2 = 0, "band", "body")
            End If
        End If
    Next
    SKW_TableRolesFor = a
End Function

' ---------------------------------------------------------------------
' The fix
' ---------------------------------------------------------------------
' The design row for a role: a design without a second header, a total or a note uses its nearest.
Private Function LookFor(ByVal z As Object, ByVal role As String) As Object
    Dim x As Object, k As Long, n As Long
    If Left$(role, 6) = "header" Then
        n = Val(Mid$(role, 7))
        For Each x In z("rows")
            If x("role") = "header" Then
                k = k + 1
                Set LookFor = x
                If k = n Then Exit Function
            End If
        Next
        Exit Function
    End If
    Set LookFor = DesignRow(z, role)
    If LookFor Is Nothing And role <> "caption" Then Set LookFor = DesignRow(z, "body")
End Function

' The design cell for the cell at column j of a row that ends at column n: first for first, last for last.
Private Function CellFor(ByVal look As Object, ByVal j As Long, ByVal n As Long) As Object
    Dim m As Long, k As Long
    m = look("cells").Count
    If j = 1 Or m = 1 Then
        k = 1
    ElseIf n = m Then
        k = j
    ElseIf j = n Then
        k = m
    Else
        k = j
        If k > m - 1 Then k = m - 1
        If k < 1 Then k = 1
        If m = 2 Then k = 2
    End If
    Set CellFor = look("cells")(k)
End Function

Private Function Num(ByVal o As Object, ByVal k As String) As Double
    If o.Exists(k) Then If Not IsNull(o(k)) Then Num = Val(CStr(o(k)))
End Function

Private Function ColorOf(ByVal hexText As String) As Long
    ColorOf = AUTO_COLOR
    If Len(hexText) = 6 Then ColorOf = RGB(CLng("&H" & Left$(hexText, 2)), CLng("&H" & Mid$(hexText, 3, 2)), CLng("&H" & Right$(hexText, 2)))
End Function

' The same for the window's picture; none is what a cell with no fill of its own shows.
Public Function SKW_FtColor(ByVal hexText As String, ByVal none As Long) As Long
    SKW_FtColor = ColorOf(hexText)
    If SKW_FtColor = AUTO_COLOR Then SKW_FtColor = none
End Function

Public Function SKW_FtDark(ByVal c As Long) As Boolean
    SKW_FtDark = ((c And 255) * 0.3 + ((c \ 256) And 255) * 0.59 + ((c \ 65536) And 255) * 0.11) < 140
End Function

Private Sub DrawEdge(ByVal b As Object, ByVal spec As String)
    Dim a As Variant
    a = Split(spec, "|")
    If UBound(a) < 2 Then Exit Sub                    ' "0": none, and the lines were taken off first
    b.LineStyle = CLng(Val(a(0)))
    b.LineWidth = CLng(Val(a(1)))
    b.Color = ColorOf(CStr(a(2)))
End Sub

' Where a cell's words are typed bold, italic and so on, before its style is set: a Collection of (what, from, to).
' whole: False for a header or caption row, whose own look says how heavy it is: typed bold and underline go there, and
' italics stay only where some of the words have them.
Private Function Emphasis(ByVal r As Object, ByVal whole As Boolean) As Collection
    Dim out As New Collection, k As Variant, v As Long, f As Object, last As Long
    For Each k In Array("Bold", "Italic", "Underline", "Superscript", "Subscript", "StrikeThrough", "Hidden")
        v = FontIs(r.Font, CStr(k))
        If Not whole And (k = "Bold" Or k = "Underline") Then
            v = 0
        ElseIf v = MIXED Then
            Set f = r.Duplicate
            f.Find.ClearFormatting
            f.Find.Text = "": f.Find.Format = True: f.Find.Forward = True: f.Find.Wrap = wdFindStop
            FontSet f.Find.Font, CStr(k)
            last = -1
            Do While f.Find.Execute
                If f.Start <= last Or f.Start >= r.End Or f.Start < r.Start Then Exit Do
                last = f.Start
                out.Add Array(CStr(k), f.Start, IIf(f.End > r.End, r.End, f.End))
                If f.End >= r.End Then Exit Do
                f.Collapse wdCollapseEnd
            Loop
        ElseIf v <> 0 And (whole Or k <> "Italic") Then
            out.Add Array(CStr(k), r.Start, r.End)
        End If
    Next
    Set Emphasis = out
End Function

Private Function FontIs(ByVal f As Object, ByVal k As String) As Long
    Select Case k
        Case "Bold": FontIs = f.Bold
        Case "Italic": FontIs = f.Italic
        Case "Underline": FontIs = f.Underline
        Case "Superscript": FontIs = f.Superscript
        Case "Subscript": FontIs = f.Subscript
        Case "StrikeThrough": FontIs = f.StrikeThrough
        Case "Hidden": FontIs = f.Hidden
    End Select
End Function

Private Sub FontSet(ByVal f As Object, ByVal k As String)
    Select Case k
        Case "Bold": f.Bold = True
        Case "Italic": f.Italic = True
        Case "Underline": f.Underline = wdUnderlineSingle
        Case "Superscript": f.Superscript = True
        Case "Subscript": f.Subscript = True
        Case "StrikeThrough": f.StrikeThrough = True
        Case "Hidden": f.Hidden = True
    End Select
End Sub

' Words in a symbol font: taking the font off would turn a check mark into a letter.
Private Sub Symbols(ByVal r As Object, ByVal out As Collection)
    Dim nm As String, k As Variant, f As Object, last As Long
    nm = r.Font.Name
    For Each k In Array("Symbol", "Wingdings", "Wingdings 2", "Wingdings 3", "Webdings")
        If LCase$(nm) = LCase$(k) Then
            out.Add Array("font:" & k, r.Start, r.End)
        ElseIf Len(nm) = 0 Then
            Set f = r.Duplicate
            f.Find.ClearFormatting
            f.Find.Text = "": f.Find.Format = True: f.Find.Forward = True: f.Find.Wrap = wdFindStop
            f.Find.Font.Name = k
            last = -1
            Do While f.Find.Execute
                If f.Start <= last Or f.Start >= r.End Or f.Start < r.Start Then Exit Do
                last = f.Start
                out.Add Array("font:" & k, f.Start, IIf(f.End > r.End, r.End, f.End))
                If f.End >= r.End Then Exit Do
                f.Collapse wdCollapseEnd
            Loop
        End If
    Next
End Sub

' The document's own style of that name; when it lacks it, the effort's template lends it. missing gets one it could not get.
Private Function StyleIn(ByVal d As Object, ByVal nm As String, ByVal missing As Object) As Object
    Dim src As String
    If Len(nm) = 0 Then Exit Function
    Set StyleIn = SKW_GetStyle(d, nm)
    If Not StyleIn Is Nothing Or missing.Exists(nm) Then Exit Function
    src = SKW_Effort()("template")
    On Error Resume Next
    If Len(src) > 0 Then Application.OrganizerCopy Source:=src, Destination:=d.FullName, Name:=nm, Object:=wdOrganizerObjectStyles
    On Error GoTo 0
    Set StyleIn = SKW_GetStyle(d, nm)
    If StyleIn Is Nothing Then missing(nm) = True Else missing("+" & nm) = True
End Function

' One cell: the words' style, fonts and place, then the cell's fill and place. ownStyle: the paragraphs keep their styles.
Private Sub FixCell(ByVal d As Object, ByVal c As Object, ByVal look As Object, ByVal role As String, ByVal sameColumns As Boolean, _
                    ByVal ownStyle As Boolean, ByVal missing As Object)
    Dim r As Object, keep As Collection, v As Variant, p As Object, st As Object, x As Object, al As Long
    Set r = c.Range.Duplicate
    r.MoveEnd wdCharacter, -1
    c.VerticalAlignment = CLng(Num(look, "valign"))
    If Not ownStyle Then
        c.Shading.Texture = 0
        c.Shading.BackgroundPatternColor = ColorOf(look("fill"))
    End If
    If c.Tables.Count > 0 Then Exit Sub              ' a table inside is left as it is
    Set keep = New Collection
    If r.End > r.Start Then
        Set keep = Emphasis(r, role = "body" Or role = "band" Or role = "part" Or role = "note")
        Symbols r, keep
    End If
    Set st = StyleIn(d, look("style"), missing)
    For Each p In c.Range.Paragraphs
        If p.Range.ListFormat.ListType = wdListNoNumbering Then
            If Not ownStyle And Not st Is Nothing Then
                If LCase$(SKW_ParaStyleName(p.Range)) <> LCase$(st.NameLocal) Then p.Style = st.NameLocal
            End If
            al = p.Alignment
            p.Reset
            If Not ownStyle Then
                If sameColumns Or Left$(role, 6) = "header" Or role = "caption" Then al = CLng(Num(look, "align"))
                If p.Alignment <> al Then p.Alignment = al
                If look.Exists("before") Then p.SpaceBefore = Num(look, "before")
                If look.Exists("after") Then p.SpaceAfter = Num(look, "after")
            ElseIf p.Alignment <> al Then
                p.Alignment = al
            End If
        End If
    Next
    Set r = c.Range
    r.Font.Reset
    If Not ownStyle Then
        If look.Exists("font") Then r.Font.Name = look("font")
        If look.Exists("size") Then r.Font.Size = Num(look, "size")
        If look.Exists("bold") Then r.Font.Bold = CBool(look("bold"))
        If look.Exists("color") Then r.Font.Color = ColorOf(look("color"))
    End If
    For Each v In keep
        Set x = d.Range(v(1), v(2))
        If Left$(v(0), 5) = "font:" Then
            x.Font.Name = Mid$(v(0), 6)
        Else
            FontSet x.Font, CStr(v(0))
        End If
    Next
End Sub

' The points a design's table is wide: its share of the text, or its own points, never more than the text.
Private Function WidthOf(ByVal z As Object, ByVal room As Single) As Single
    Dim s As String
    s = z("width")
    If Right$(s, 1) = "%" Then WidthOf = room * Val(s) / 100 Else WidthOf = Val(s)
    If WidthOf > room Or WidthOf <= 0 Then WidthOf = room
End Function

Private Function RoomFor(ByVal t As Object) As Single
    With t.Range.Sections(1).PageSetup
        RoomFor = .PageWidth - .LeftMargin - .RightMargin
        If .TextColumns.Count > 1 Then RoomFor = .TextColumns(1).Width
    End With
End Function

' Widths go on only when the columns match and every row is whole or one cell across. Returns why not, or "".
Private Function SetWidths(ByVal t As Object, ByVal rd As Object, ByVal z As Object) As String
    Dim r As Variant, c As Object, wide As Single, i As Long, cs As Collection
    If t.NestingLevel > 1 Then SetWidths = "it stands inside another table": Exit Function
    If z("widths").Count = 0 Then SetWidths = "the design's own columns can't be read": Exit Function
    If Num(z, "columns") <> rd("cols") Then SetWidths = "it has " & rd("cols") & " columns and the design has " & z("columns"): Exit Function
    For Each r In rd("cells").Keys
        Set cs = rd("cells")(r)
        If cs.Count > 1 And rd("last")(r) <> rd("cols") Then SetWidths = "row " & r & " has merged cells": Exit Function
    Next
    wide = WidthOf(z, RoomFor(t))
    t.AllowAutoFit = False
    t.PreferredWidthType = wdPreferredWidthPoints
    t.PreferredWidth = wide
    For Each r In rd("cells").Keys
        Set cs = rd("cells")(r)
        If cs.Count = 1 And rd("last")(r) = 1 And rd("cols") > 1 Then
            cs(1).Width = wide
        Else
            For i = 1 To cs.Count
                Set c = cs(i)
                c.Width = wide * Val(CStr(z("widths")(c.ColumnIndex))) / 100
            Next
        End If
    Next
End Function

' Gives a table a design. The caller has read the table, started the Undo step and paused track changes. onIt: the document is
' on the effort's template, so its caption number is repaired too. note: what was left, in words. Returns the caption repair.
Public Function SKW_TableApply(ByVal d As Object, ByVal t As Object, ByVal rd As Object, ByVal z As Object, ByVal first As String, ByVal heads As Long, _
                               ByVal onIt As Boolean, ByVal missing As Object, ByRef note As String) As Boolean
    Dim roles As Variant, r As Long, look As Object, c As Object, dc As Object, role As String, same As Boolean, w As String, p As String, k As String
    Dim lastHead As Long, x As Object, foot As Long, i As Long, cap As Object, capNote As String
    note = ""
    roles = SKW_TableRolesFor(rd, z, first, heads)
    same = (Num(z, "columns") = rd("cols"))       ' a number in the app's file is read as text, and text never equals a number
    ' The caption's number first, in the table or in the paragraph above it, so the look below covers what it puts in.
    If first = "caption" Then
        Set cap = t.Range.Cells(1).Range.Paragraphs(1).Range
    Else
        Set cap = CaptionAbove(d, t)
    End If
    If Not cap Is Nothing Then
        If onIt Then
            SKW_TableApply = SKW_CapNumberFix(d, cap, w)
            If Len(w) > 0 Then capNote = " The caption's number was left: " & w & "."
        Else
            capNote = " The caption's number was left as it is."
        End If
    End If
    t.Borders.Enable = False
    Set x = z("margins")
    t.TopPadding = Num(x, "top"): t.LeftPadding = Num(x, "left"): t.BottomPadding = Num(x, "bottom"): t.RightPadding = Num(x, "right")
    If t.NestingLevel = 1 Then
        t.Rows.Alignment = CLng(Num(z, "align"))
        If Num(z, "align") = 0 Then t.Rows.LeftIndent = Num(z, "indent")
    End If
    w = SetWidths(t, rd, z)
    If Len(w) > 0 Then note = "The column widths stay: " & w & "."
    For r = 1 To rd("n")
        role = roles(r)
        If r Mod 10 = 0 Then SKW_Pulse
        If Len(role) > 0 Then
            Set look = LookFor(z, role)
            If role = "caption" And look Is Nothing Then
                note = note & " The design has no caption row, so the caption row keeps its look."
            ElseIf Not look Is Nothing Then
                For Each c In rd("cells")(r)
                    Set dc = CellFor(look, c.ColumnIndex, rd("last")(r))
                    FixCell d, c, dc, IIf(Left$(role, 6) = "header", "header", role), same, role = "part", missing
                    DrawEdge c.Borders(wdBorderTop), dc("top")
                    DrawEdge c.Borders(wdBorderLeft), dc("left")
                    DrawEdge c.Borders(wdBorderBottom), dc("bottom")
                    DrawEdge c.Borders(wdBorderRight), dc("right")
                    If c.ColumnIndex = rd("last")(r) Then DrawEdge c.Borders(wdBorderRight), look("cells")(look("cells").Count)("right")
                    RowTall c, Num(look, "height"), look("exact")
                Next
                RowFlags rd("cells")(r), look("keep"), False, False
                If look("repeat") And (role = "caption" Or Left$(role, 6) = "header") Then lastHead = r
            End If
        End If
    Next
    ' The line under the last row is the design's own, whatever that row is.
    foot = z("foot").Count
    If foot > 0 And rd("cells").Exists(rd("n")) Then
        For Each c In rd("cells")(rd("n"))
            i = c.ColumnIndex
            If i > foot Then i = foot
            DrawEdge c.Borders(wdBorderBottom), z("foot")(i)
        Next
    End If
    ' Word repeats rows only from the first one down, so a caption row repeats with the header.
    For r = 1 To lastHead
        If rd("cells").Exists(r) Then RowFlags rd("cells")(r), True, True, True
    Next
    For r = 1 To rd("n")
        If roles(r) = "part" Then note = note & " Row " & r & " is one cell across and keeps its style and fill.": Exit For
    Next
    SKW_MarkIn d, t.Range, p, k, True
    Set x = t.Range.Cells(1).Range
    x.Collapse wdCollapseStart
    SKW_PutPartMark d, x, z("part"), z("look")
    note = note & capNote
    note = Trim$(note)
End Function

Private Sub RowTall(ByVal c As Object, ByVal pts As Double, ByVal exact As Boolean)
    On Error Resume Next
    If pts > 0 Then
        c.HeightRule = IIf(exact, wdRowHeightExactly, wdRowHeightAtLeast)
        c.Height = pts
    Else
        c.HeightRule = wdRowHeightAuto
    End If
End Sub

' Row settings that Word can't reach in a table merged downward are set as far as it lets us.
Private Sub RowFlags(ByVal cs As Collection, ByVal together As Boolean, ByVal repeat As Boolean, ByVal onlyRepeat As Boolean)
    On Error Resume Next
    If Not onlyRepeat Then cs(1).Range.Rows.AllowBreakAcrossPages = Not together
    cs(1).Range.Rows.HeadingFormat = repeat
End Sub

' The caption in the paragraph above a table, or Nothing.
Private Function CaptionAbove(ByVal d As Object, ByVal t As Object) As Object
    Dim r As Object, f As Object
    If t.NestingLevel > 1 Or t.Range.Start = 0 Then Exit Function
    Set r = d.Range(t.Range.Start - 1, t.Range.Start - 1).Paragraphs(1).Range
    If r.Information(wdWithInTable) Then Exit Function
    If InStr(LCase$(SKW_ParaStyleName(r)), "caption") > 0 Then Set CaptionAbove = r: Exit Function
    For Each f In r.Fields
        If f.Type = wdFieldSequence And Rx("^\s*table\b", r.Text) Then Set CaptionAbove = r
    Next
End Function

' ---------------------------------------------------------------------
' What the window shows, and its two buttons
' ---------------------------------------------------------------------
' The table at the cursor. why: there is none to work on.
'   t, rd             the table and what SKW_TableRead says
'   known             its design's place in the list, 0 when it does not say one
'   guess             the place of the design that fits best
'   first, heads      row 1 and how many header rows, as read; first is "" when only a person can tell
'   words             a line that names the table
Public Function SKW_FtHere(ByRef why As String) As Object
    Dim res As Object, d As Object, t As Object, rd As Object, part As String, look As String, i As Long, z As Object, best As Double, score As Double
    why = ""
    If Documents.Count = 0 Then why = "Open a document first.": Exit Function
    why = SKW_NoDesigns()
    If Len(why) > 0 Then Exit Function
    If SKW_DesignRows("table_designs").Count = 0 Then why = "The effort's template has no table Quick Part yet. Add one on the Quick Parts page in Stationkeeper.": Exit Function
    Set d = ActiveDocument
    If Not Selection.Information(wdWithInTable) Then why = "Put the cursor in a table.": Exit Function
    Set t = Selection.Tables(1)
    Set rd = SKW_TableRead(t)
    If rd("n") = 0 Then why = "This table's cells can't be read.": Exit Function
    Set res = CreateObject("Scripting.Dictionary")
    Set res("t") = t: Set res("rd") = rd: Set res("doc") = d
    res("start") = t.Range.Start
    res("known") = 0: res("guess") = 1: res("old") = False
    If SKW_MarkIn(d, t.Range, part, look) Then
        For Each z In SKW_DesignRows("table_designs")
            i = i + 1
            If LCase$(z("part")) = part Then res("known") = i: res("old") = (LCase$(z("look")) <> look)
        Next
    End If
    i = 0: best = -1000
    For Each z In SKW_DesignRows("table_designs")
        i = i + 1
        score = -Abs(z("columns") - rd("cols"))
        If (DesignRow(z, "caption") Is Nothing) = (rd("first") = "caption") Then score = score - 0.5
        If score > best Then best = score: res("guess") = i
    Next
    res("first") = rd("first"): res("heads") = rd("heads")
    res("words") = "Table on page " & SKW_Page(t.Range) & ", " & rd("n") & " rows, " & rd("cols") & " columns: " & SKW_Excerpt(rd("words")(1), 50)
    Set SKW_FtHere = res
End Function

' Fixes the table of st with design number k. Returns what it did in words; ok: it was done.
Public Function SKW_FtFix(ByVal st As Object, ByVal k As Long, ByVal first As String, ByVal heads As Long, ByRef ok As Boolean) As String
    Dim d As Object, t As Object, z As Object, msg As String, track As Boolean, onIt As Boolean, why As String, missing As Object, note As String, did As Boolean
    ok = False
    Set d = st("doc"): Set t = st("t")
    msg = SKW_Begin("Fix this table", True)
    If Len(msg) > 0 Then SKW_FtFix = msg: Exit Function
    If d.ProtectionType <> wdNoProtection Then SKW_Finish: SKW_FtFix = "This document is protected. Nothing was changed.": Exit Function
    Set z = SKW_DesignRows("table_designs")(k)
    Set missing = CreateObject("Scripting.Dictionary")
    onIt = SKW_OnTemplate(d, why)
    track = d.TrackRevisions
    SKW_UndoMark d
    On Error GoTo Fail
    d.TrackRevisions = False
    did = SKW_TableApply(d, t, SKW_TableRead(t), z, first, heads, onIt, missing, note)
    If onIt Then SKW_UpdateNumbers d
    d.TrackRevisions = track
    On Error GoTo 0
    SKW_Finish
    ok = True
    SKW_FtFix = "Done: this table is " & z("name") & " now." & IIf(did, " Its caption number was fixed.", "") & IIf(Len(note) > 0, " " & note, "") & _
        IIf(onIt, "", " " & why) & StyleWords(missing) & " One Ctrl+Z undoes it."
    Exit Function
Fail:
    msg = Err.Description
    On Error Resume Next
    d.TrackRevisions = track
    On Error GoTo 0
    SKW_Finish
    SKW_PutBack d
    SKW_FtFix = "Stopped: " & msg & ". The table was put back as it was."
End Function

Private Function StyleWords(ByVal missing As Object) As String
    Dim k As Variant, a As String, b As String
    For Each k In missing.Keys
        If Left$(k, 1) = "+" Then a = a & IIf(Len(a) > 0, ", ", "") & Mid$(k, 2) Else b = b & IIf(Len(b) > 0, ", ", "") & k
    Next
    If Len(a) > 0 Then StyleWords = " Styles added to this document: " & a & "."
    If Len(b) > 0 Then StyleWords = StyleWords & " Styles this document lacks: " & b & "."
End Function

' How many tables of the document say which design they are, and how many do not.
Public Sub SKW_FtCount(ByVal d As Object, ByRef known As Long, ByRef others As Long)
    Dim t As Object, part As String, look As String
    known = 0: others = 0
    For Each t In d.Tables
        If SKW_MarkIn(d, t.Range, part, look) Then
            If SKW_DesignOf(part) Is Nothing Then others = others + 1 Else known = known + 1
        Else
            others = others + 1
        End If
    Next
End Sub

' Every table, in a copy of the document. Each takes the design it says; one that says none takes design k when others is True,
' else it is left. One whose first rows only a person can tell apart is left. Lists every table and what happened.
Public Function SKW_FtFixAll(ByVal d As Object, ByVal k As Long, ByVal others As Boolean) As String
    Dim c As Object, target As String, msg As String, t As Object, z As Object, rd As Object, part As String, look As String, i As Long, n As Long, nLeft As Long
    Dim rows As New Collection, missing As Object, onIt As Boolean, why As String, note As String, heads As Long, pick As Object, total As Long, said As String
    If d.ProtectionType <> wdNoProtection Then SKW_FtFixAll = "This document is protected. Nothing was changed.": Exit Function
    d.Activate
    Set pick = SKW_DesignRows("table_designs")(k)
    Set missing = CreateObject("Scripting.Dictionary")
    On Error GoTo Fail
    msg = SKW_CopyOpen("tables fixed", target, c)
    If Len(msg) > 0 Then SKW_FtFixAll = msg: Exit Function
    onIt = SKW_OnTemplate(c, why)
    SKW_ProgressTitle "Fix every table: working in a copy"
    Application.ScreenUpdating = False
    total = c.Tables.Count
    SKW_Steps total, "Table"
    For Each t In c.Tables
        i = i + 1
        SKW_Step
        Set z = Nothing
        If SKW_MarkIn(c, t.Range, part, look) Then Set z = SKW_DesignOf(part)
        said = ""
        If z Is Nothing Then
            If others Then Set z = pick Else said = "It does not say which design it is"
        End If
        Set rd = SKW_TableRead(t)
        If Len(said) = 0 Then
            If rd("n") = 0 Then
                said = "Its cells can't be read"
            ElseIf rd("first") = "" Then
                said = "Its first row could be a caption or a header"
            End If
        End If
        If Len(said) > 0 Then
            nLeft = nLeft + 1
            rows.Add SKW_Row(i, SKW_Page(t.Range), FirstWords(rd), "Left as it was", said)
        Else
            heads = rd("heads")
            If heads = 0 Then heads = SKW_DesignHeads(z)
            SKW_TableApply c, t, rd, z, rd("first"), heads, onIt, missing, note
            n = n + 1
            rows.Add SKW_Row(i, SKW_Page(t.Range), FirstWords(rd), z("name"), note)
        End If
        c.UndoClear
    Next
    If onIt Then SKW_UpdateNumbers c
    SKW_Status "Saving the copy..."
    c.Save
    Application.ScreenUpdating = True
    Application.StatusBar = False
    SKW_ProgressDone
    msg = n & " of " & total & " tables fixed in a copy, " & nLeft & " left: " & Mid$(target, InStrRev(target, "\") + 1) & "."
    SKW_Report "Fix Every Table", msg & IIf(onIt, "", " " & why & " Caption numbers were left.") & StyleWords(missing), Array("Table", "Page", "First words", "Design", "Look at"), rows
    SKW_FtFixAll = msg & " The copy and a list are open; your document is not changed."
    Exit Function
Fail:
    msg = Err.Description
    Application.ScreenUpdating = True
    Application.StatusBar = False
    SKW_ProgressDone
    SKW_FtFixAll = "Stopped: " & msg & ". Your document is not changed."
End Function

Private Function FirstWords(ByVal rd As Object) As String
    If rd("n") > 0 Then FirstWords = SKW_Excerpt(rd("words")(1), 60)
End Function
