Attribute VB_Name = "SKW_Capture"
' =====================================================================
' Stationkeeper Tools: capture for the effort (1.17.0; to the effort only since 1.52.0).
' 1.52.0 (MC1, open item 214; claude/stationkeeper-decisions-macros.md, "Macro catalog: categories, and macros never
' change a Global list"; his words 2026-12-20 17:36 MT "the macros fix and enforce but should not be the source of
' changes to the global lists of any kind", 17:41 MT "Can it be strictly about the effort lists maybe?", 17:46 MT, and
' his card "On the effort at once", 18:10 MT). A capture is kept for the effort the document belongs to (its folder, or
' the linked effort), in its own file in the effort's Stationkeeper Data folder, never in a file of the app's or in the
' Global Standards workbook, so the app may be open:
'   CaptureStyles              the document's styles the effort lacks     -> styles_word.json
'   CaptureBannedPhrase        a phrase to avoid                          -> phrases_word.json
'   CaptureHeadingNumbering    the document's heading numbering           -> headings_word.json
'   each {"format": 1, "added": [{..., "document", "at"}]}. Stationkeeper 4.269.0 (macrocapture.py) puts each capture
'   on the open effort's list, in use at once and marked Added from Macro, when a page opens or its window comes back
'   to the front. Each tool reports first and writes only on a yes.
' SKW_BookWrite (the workbook writer, 1.17.0) stays for the tools that write a workbook the person chose.
' 1.31.0: Capture Styles writes the forms agreed 2026-12-03 (shared shapes point 4; the column lists page, "Agreed
' 2026-12-03"), as Stationkeeper 4.109.0 writes them: Type in Word's words; Tab stops in inches with the kind and the
' leader; the four borders as width, color, then the line and the distance; Shading; and the 16 values a style sets
' itself (Strikethrough to Order in the gallery). Theme font and Linked style are left blank, as the app leaves them
' for a style it learns from a file.
' =====================================================================
Option Explicit

Public SKW_LastBookBackup As String      ' the copy kept before the last write
Public SKW_CapTestDir As String          ' tests: the effort's Stationkeeper Data folder

Private Const CAP_STYLES As String = "styles_word.json"
Private Const CAP_PHRASES As String = "phrases_word.json"
Private Const CAP_HEADINGS As String = "headings_word.json"
Private Const CAP_PARTS As String = "parts_word.json"
Private Const CAP_NONE As String = "This document is not in a Stationkeeper effort's folder, and no effort is linked, so there is nowhere to keep it. Nothing was written."
Private Const CAP_TAKEN As String = " The Stationkeeper app puts it on the effort's list, in use at once and marked Added from Macro, when a page opens there or you come back to it. No Global list is changed."

Private Function Q(ByVal s As String) As String
    Q = """" & Replace(Replace(s, "\", "\\"), """", "\""") & """"
End Function

Private Function JVal(ByVal v As Variant) As String
    Select Case VarType(v)
        Case vbBoolean: JVal = IIf(v, "true", "false")
        Case vbString: JVal = Q(CStr(v))
        Case Else
            JVal = Trim$(Str$(v))
            If Left$(JVal, 1) = "." Then JVal = "0" & JVal             ' 1.52.0: JSON needs 0.75, not .75
            If Left$(JVal, 2) = "-." Then JVal = "-0" & Mid$(JVal, 2)
    End Select
End Function

Private Function CellText(ByVal v As Variant) As String
    On Error Resume Next
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbBoolean Then CellText = IIf(v, "True", "False"): Exit Function
    If VarType(v) = vbDouble Or VarType(v) = vbSingle Then
        CellText = Trim$(Str$(Round(v, 4)))
        If Left$(CellText, 1) = "." Then CellText = "0" & CellText
        If Left$(CellText, 2) = "-." Then CellText = "-0" & Mid$(CellText, 2)
        Exit Function
    End If
    CellText = Trim$(CStr(v))
End Function

' Is the file free to write? Excel holding it open locks it.
Private Function FileFree(ByVal p As String) As Boolean
    Dim f As Integer
    On Error GoTo Held
    f = FreeFile
    Open p For Binary Access Read Write Lock Read Write As #f
    Close #f
    FileFree = True
    Exit Function
Held:
    On Error Resume Next
    Close #f
End Function

Private Function BackupOf(ByVal p As String) As String
    Dim d As String, nm As String
    On Error Resume Next
    d = Environ$("LOCALAPPDATA") & "\Stationkeeper Macros"
    If Len(Dir$(d, vbDirectory)) = 0 Then MkDir d
    d = d & "\Workbook backups"
    If Len(Dir$(d, vbDirectory)) = 0 Then MkDir d
    nm = Mid$(p, InStrRev(p, "\") + 1)
    BackupOf = d & "\" & Left$(nm, InStrRev(nm, ".") - 1) & " " & Format$(Now, "yyyy-mm-dd hhnnss") & Mid$(nm, InStrRev(nm, "."))
    Err.Clear
    FileCopy p, BackupOf
    If Err.Number <> 0 Then BackupOf = ""
End Function

' Writes rows to one sheet of the Global Standards workbook.
'   rows: each a Dictionary. Its entries are column header -> value. Two special entries:
'         "*other" -> a Dictionary of app key -> value for the Other Word settings column
'         "*keys"  -> a Dictionary of column header (lower case) -> app key, for values whose column the sheet lacks
'   keyHeader: the column that names a row.   update: change the cells of a row that is already there.
' Returns "" when it worked, else why not. added, changed and same count rows.
Public Function SKW_BookWrite(ByVal sheet As String, ByVal keyHeader As String, ByVal rows As Collection, ByVal update As Boolean, _
                              ByRef added As Long, ByRef changed As Long, ByRef same As Long) As String
    SKW_BookWrite = SKW_BookWriteTo(SKW_StandardsPath(), sheet, keyHeader, rows, update, added, changed, same)
End Function

' The same writer for a workbook named by its path (1.21.0): the work PC proofs write a scratch workbook and a copy with it.
Public Function SKW_BookWriteTo(ByVal p As String, ByVal sheet As String, ByVal keyHeader As String, ByVal rows As Collection, ByVal update As Boolean, _
                                ByRef added As Long, ByRef changed As Long, ByRef same As Long) As String
    Dim xl As Object, wb As Object, ws As Object, hdr As Object, c As Long, lastCol As Long, lastRow As Long, r As Long
    Dim have As Object, row As Object, k As Variant, key As String, at As Long, h As String, other As String, o As Object, keys As Object
    Dim did As Boolean, ed As String, isNew As Boolean, setCol As Long
    added = 0: changed = 0: same = 0
    SKW_LastBookBackup = ""
    If Len(p) = 0 Then SKW_BookWriteTo = "No Global Standards workbook is chosen. Choose the Stationkeeper app's Global Standards.xlsx first. Nothing was written.": Exit Function
    If Len(Dir$(p)) = 0 Then SKW_BookWriteTo = "The Global Standards workbook was not found: " & p & ". Nothing was written.": Exit Function
    If Not FileFree(p) Then
        SKW_BookWriteTo = "The Global Standards workbook is open in Excel or held by another program. Close it there and run this again. Nothing was written."
        Exit Function
    End If
    SKW_LastBookBackup = BackupOf(p)
    If Len(SKW_LastBookBackup) = 0 Then SKW_BookWriteTo = "A copy of the workbook could not be kept first, so nothing was written.": Exit Function
    On Error GoTo Fail
    SKW_Status "Writing to the Global Standards workbook..."
    Set xl = CreateObject("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    Set wb = xl.Workbooks.Open(FileName:=p, UpdateLinks:=0, ReadOnly:=False, AddToMru:=False)
    On Error Resume Next
    Set ws = wb.Worksheets(sheet)
    On Error GoTo Fail
    If ws Is Nothing Then
        wb.Close False: xl.Quit
        SKW_BookWriteTo = "The workbook has no " & sheet & " sheet. The Stationkeeper app writes that sheet; open the app once so it does, then run this again. Nothing was written."
        Exit Function
    End If
    Set hdr = CreateObject("Scripting.Dictionary")
    lastCol = ws.UsedRange.Columns.Count + ws.UsedRange.Column - 1
    For c = 1 To lastCol
        h = LCase$(Trim$(CellText(ws.Cells(1, c).Value)))
        If Len(h) > 0 And Not hdr.Exists(h) Then hdr(h) = c
    Next
    ' 1.24.0: a column the workbook names the new, plain way is written to under the name the tools use.
    If Len(SKW_NewNames(sheet)) > 0 Then
        For Each k In Split(SKW_NewNames(sheet), "|")
            h = Left$(k, InStr(k, "=") - 1)
            If hdr.Exists(h) And Not hdr.Exists(Mid$(k, InStr(k, "=") + 1)) Then hdr(Mid$(k, InStr(k, "=") + 1)) = hdr(h)
        Next
    End If
    If Not hdr.Exists(LCase$(keyHeader)) Then
        wb.Close False: xl.Quit
        SKW_BookWriteTo = "The " & sheet & " sheet has no " & keyHeader & " column. Nothing was written."
        Exit Function
    End If
    lastRow = ws.Cells(ws.Rows.Count, hdr(LCase$(keyHeader))).End(-4162).Row
    If lastRow < 1 Then lastRow = 1
    ' 1.32.0: on Styles a row is told apart by Name and Set together (his answer to U2, 2026-12-03); a blank Set is in
    ' every style set. A row given with no Set is the name's blank-Set row.
    If LCase$(Trim$(sheet)) = "styles" And hdr.Exists("set") Then setCol = hdr("set")
    Set have = CreateObject("Scripting.Dictionary")
    For r = 2 To lastRow
        key = LCase$(CellText(ws.Cells(r, hdr(LCase$(keyHeader))).Value))
        If Len(key) > 0 And setCol > 0 Then key = key & "|" & LCase$(Trim$(CellText(ws.Cells(r, setCol).Value)))
        If Len(key) > 0 And Not have.Exists(key) Then have(key) = r
    Next
    For Each row In rows
        key = LCase$(Trim$(CStr(row(keyHeader))))
        If Len(key) > 0 And setCol > 0 Then
            If row.Exists("Set") Then key = key & "|" & LCase$(Trim$(CStr(row("Set")))) Else key = key & "|"
        End If
        If Len(key) > 0 Then
            isNew = Not have.Exists(key)
            If isNew Or update Then
                If isNew Then
                    lastRow = lastRow + 1
                    at = lastRow
                    have(key) = at
                Else
                    at = have(key)
                End If
                did = False
                Set keys = Nothing
                If row.Exists("*keys") Then Set keys = row("*keys")
                Set o = CreateObject("Scripting.Dictionary")
                If row.Exists("*other") Then
                    For Each k In row("*other").Keys
                        o(k) = row("*other")(k)
                    Next
                End If
                For Each k In row.Keys
                    If Left$(k, 1) <> "*" Then
                        h = LCase$(CStr(k))
                        If hdr.Exists(h) Then
                            ' 1.26.0: a choice in an older word and the same choice in Word's words are the same: left as it is.
                            If CellText(ws.Cells(at, hdr(h)).Value) <> CellText(row(k)) And Not SKW_SameChoice(sheet, h, ws.Cells(at, hdr(h)).Value, row(k)) Then
                                ' 1.31.0: a Tab stops cell is text, so one stop in inches (0.5) stays the stop, not a number.
                                If h = "tab stops" Then ws.Cells(at, hdr(h)).NumberFormat = "@"
                                ws.Cells(at, hdr(h)).Value = row(k)
                                ' 1.25.0: Excel turns some text into something else as it lands (%1 becomes 0.01, a
                                ' leading = becomes a formula). Such a cell is made a text cell and written again.
                                If VarType(row(k)) = vbString Then
                                    If CellText(ws.Cells(at, hdr(h)).Value) <> CellText(row(k)) Then
                                        ws.Cells(at, hdr(h)).NumberFormat = "@"
                                        ws.Cells(at, hdr(h)).Value = row(k)
                                    End If
                                End If
                                did = True
                            End If
                        ElseIf Not keys Is Nothing Then
                            ' A value whose column this workbook does not have yet: it rides in Other Word settings.
                            ' 1.26.0: there a choice stays in the app's older word, which is what the app reads in that cell.
                            If keys.Exists(h) Then
                                If Len(SKW_ChoiceMeaning(h, row(k))) > 0 Then
                                    If Len(SKW_ChoiceOld(h, row(k))) > 0 Then o(keys(h)) = SKW_ChoiceOld(h, row(k))
                                ElseIf SKW_IsChoiceColumn(sheet, h) Then
                                    ' 1.31.0: an agreed choice word, as the app holds it there (Type in lower case).
                                    o(keys(h)) = SKW_ChoiceHeld(sheet, h, row(k))
                                Else
                                    o(keys(h)) = row(k)
                                End If
                            End If
                        End If
                    End If
                Next
                If isNew And o.Count > 0 And hdr.Exists("other word settings") Then
                    other = ""
                    For Each k In o.Keys
                        other = other & IIf(Len(other) > 0, ", ", "") & Q(CStr(k)) & ": " & JVal(o(k))
                    Next
                    ws.Cells(at, hdr("other word settings")).Value = "{" & other & "}"
                End If
                If isNew Then
                    added = added + 1
                ElseIf did Then
                    changed = changed + 1
                Else
                    same = same + 1
                End If
            Else
                same = same + 1
            End If
        End If
    Next
    If added + changed > 0 Then wb.Save
    wb.Close False
    xl.Quit
    ' The tools read the workbook again.
    If LCase$(p) = LCase$(SKW_StandardsPath()) Then SKW_SetStandardsPath p
    Exit Function
Fail:
    ed = Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    If Not xl Is Nothing Then xl.Quit
    SKW_BookWriteTo = "Stopped: " & ed & ". The workbook was closed without saving. The copy kept first is " & SKW_LastBookBackup & "."
End Function

' ---------------------------------------------------------------------
' Styles
' ---------------------------------------------------------------------
Private Function HexOf(ByVal c As Long) As String
    If c < 0 Then Exit Function               ' automatic
    HexOf = Right$("0" & Hex$(c And &HFF), 2) & Right$("0" & Hex$((c \ 256) And &HFF), 2) & Right$("0" & Hex$((c \ 65536) And &HFF), 2)
End Function

Private Sub Prop(ByVal row As Object, ByVal keys As Object, ByVal label As String, ByVal key As String, ByVal v As Variant)
    If VarType(v) = vbString Then
        If Len(v) = 0 Then Exit Sub
    End If
    row(label) = v
    keys(LCase$(label)) = key
End Sub

' ---------------------------------------------------------------------
' 1.31.0: a style's own definition in the document's XML, read as Stationkeeper 4.109.0 reads it
' (prodengine word_ops.effective and style_extras.read, stylecells for the cells).
' ---------------------------------------------------------------------
Private Function XText(ByVal s As String) As String
    s = Replace(s, "&lt;", "<")
    s = Replace(s, "&gt;", ">")
    s = Replace(s, "&quot;", """")
    s = Replace(s, "&apos;", "'")
    XText = Replace(s, "&amp;", "&")
End Function

' The text from a to just before b, or "".
Private Function Seg(ByVal s As String, ByVal a As String, ByVal b As String) As String
    Dim p As Long, q As Long
    p = InStr(1, s, a)
    If p = 0 Then Exit Function
    q = InStr(p, s, b)
    If q = 0 Then Exit Function
    Seg = Mid$(s, p, q - p)
End Function

' The start tag of the first element named tg (w:tab, w:top ...), or "".
Private Function TagOf(ByVal s As String, ByVal tg As String, Optional ByVal from As Long = 1) As String
    Dim p As Long, q As Long, nx As String
    p = InStr(from, s, "<" & tg)
    Do While p > 0
        nx = Mid$(s, p + Len(tg) + 1, 1)
        If nx = " " Or nx = "/" Or nx = ">" Then
            q = InStr(p, s, ">")
            If q > 0 Then TagOf = Mid$(s, p, q - p + 1)
            Exit Function
        End If
        p = InStr(p + 1, s, "<" & tg)
    Loop
End Function

' An attribute of a start tag (w:val ...), or "" when it has none.
Private Function AttrOf(ByVal tg As String, ByVal nm As String) As String
    Dim p As Long, q As Long
    p = InStr(1, tg, " " & nm & "=""")
    If p = 0 Then Exit Function
    p = p + Len(nm) + 3
    q = InStr(p, tg, """")
    If q > p Then AttrOf = XText(Mid$(tg, p, q - p))
End Function

' On or off, as Word writes a switch: no w:val is on; 0, false and off are off.
Private Function IsOn(ByVal tg As String) As Boolean
    Dim v As String
    v = LCase$(AttrOf(tg, "w:val"))
    IsOn = Not (v = "0" Or v = "false" Or v = "off")
End Function

' Every style of the document's XML: "n:" & its name in lower case -> its XML, "i:" & its id -> its XML, and "pdef" ->
' the document's default paragraph values.
Private Function StyleXml(ByVal d As Object) As Object
    Dim x As String, o As Object, p As Long, q As Long, c As String, nm As String, id As String
    Set o = CreateObject("Scripting.Dictionary")
    Set StyleXml = o
    On Error Resume Next
    x = d.Range(0, 0).WordOpenXML
    If InStr(1, x, "<w:style ") = 0 Then x = d.Content.WordOpenXML
    On Error GoTo 0
    o("pdef") = Seg(Seg(x, "<w:pPrDefault>", "</w:pPrDefault>"), "<w:pPr>", "</w:pPr>")
    p = InStr(1, x, "<w:style ")
    Do While p > 0
        q = InStr(p, x, "</w:style>")
        If q = 0 Then Exit Do
        c = Mid$(x, p, q - p)
        nm = LCase$(AttrOf(TagOf(c, "w:name"), "w:val"))
        id = AttrOf(Left$(c, InStr(1, c, ">")), "w:styleId")
        If Len(nm) > 0 And Not o.Exists("n:" & nm) Then o("n:" & nm) = c
        If Len(id) > 0 And Not o.Exists("i:" & id) Then o("i:" & id) = c
        p = InStr(q, x, "<w:style ")
    Loop
End Function

' A style's paragraph values: its own, then each style it is based on, then the document's defaults, as Word resolves them.
Private Function ChainP(ByVal sx As Object, ByVal own As String) As Collection
    Dim c As New Collection, cur As String, id As String, n As Long
    cur = own
    Do While Len(cur) > 0 And n < 20
        c.Add Seg(cur, "<w:pPr>", "</w:pPr>")
        id = AttrOf(TagOf(cur, "w:basedOn"), "w:val")
        cur = ""
        If Len(id) > 0 Then
            If sx.Exists("i:" & id) Then cur = sx("i:" & id)
        End If
        n = n + 1
    Loop
    c.Add sx("pdef")
    Set ChainP = c
End Function

' A number as Python's {:g} writes it (0.5, 1, 2.25).
Private Function GNum(ByVal v As Double) As String
    GNum = CellText(CDbl(v))
End Function

' A number as Python writes a float in JSON (468.0, 22.5).
Private Function PyFloat(ByVal v As Double) As String
    If v = Int(v) Then PyFloat = Trim$(Str$(v)) & ".0" Else PyFloat = CellText(CDbl(v))
End Function

' A number held as Stationkeeper holds it: a whole number as is, else to two places.
Private Function NumOf(ByVal t As String, ByVal dv As Double) As Variant
    If Len(t) = 0 Or Not IsNumeric(t) Then NumOf = Empty: Exit Function
    NumOf = Round(Val(t) / dv, 2)
End Function

' The Tab stops cell: "0.5; 3.25 Center; 6.5 Right Dots". A leader the agreed words do not name (heavy, middle dot)
' keeps the whole cell in the bracket form in points, which both tools read. Cleared stops are not listed, as the app
' does not list them. "" when the style shows none.
Private Function TabsCell(ByVal sx As Object, ByVal own As String) As String
    Dim pp As Variant, tb As String, p As Long, tg As String, n As Long, i As Long, j As Long
    Dim pos() As Double, kd() As String, ld() As String, t As Double, ts As String, odd As Boolean, s As String, w As String
    For Each pp In ChainP(sx, own)
        If InStr(1, pp, "<w:tabs>") > 0 Then tb = Seg(pp, "<w:tabs>", "</w:tabs>"): Exit For
    Next
    If Len(tb) = 0 Then Exit Function
    ReDim pos(0 To 60): ReDim kd(0 To 60): ReDim ld(0 To 60)
    p = 1
    Do
        tg = TagOf(tb, "w:tab", p)
        If Len(tg) = 0 Then Exit Do
        p = InStr(p, tb, tg) + Len(tg)
        If AttrOf(tg, "w:val") <> "clear" And n <= 60 Then
            pos(n) = Round(Val(AttrOf(tg, "w:pos")) / 20, 2)
            kd(n) = AttrOf(tg, "w:val"): If Len(kd(n)) = 0 Then kd(n) = "left"
            ld(n) = AttrOf(tg, "w:leader"): If Len(ld(n)) = 0 Then ld(n) = "none"
            If ld(n) <> "none" And ld(n) <> "dot" And ld(n) <> "hyphen" And ld(n) <> "underscore" Then odd = True
            n = n + 1
        End If
    Loop
    If n = 0 Then Exit Function
    For i = 1 To n - 1                       ' by position, as the app sorts them
        For j = i To 1 Step -1
            If pos(j) >= pos(j - 1) Then Exit For
            t = pos(j): pos(j) = pos(j - 1): pos(j - 1) = t
            ts = kd(j): kd(j) = kd(j - 1): kd(j - 1) = ts
            ts = ld(j): ld(j) = ld(j - 1): ld(j - 1) = ts
        Next
    Next
    For i = 0 To n - 1
        If odd Then
            s = s & IIf(i > 0, ", ", "") & "[" & PyFloat(pos(i)) & ", """ & kd(i) & """, """ & ld(i) & """]"
        Else
            w = GNum(Round(pos(i) / 72, 4))
            Select Case kd(i)
                Case "center": w = w & " Center"
                Case "right", "end": w = w & " Right"
                Case "decimal": w = w & " Decimal"
                Case "bar": w = w & " Bar"
                Case "left", "start"
                Case Else: w = w & " " & UCase$(Left$(kd(i), 1)) & Mid$(kd(i), 2)
            End Select
            Select Case ld(i)
                Case "dot": w = w & " Dots"
                Case "hyphen": w = w & " Dashes"
                Case "underscore": w = w & " Line"
            End Select
            s = s & IIf(i > 0, "; ", "") & w
        End If
    Next
    If odd Then s = "[" & s & "]"
    TabsCell = s
End Function

' A border cell (side: top, bottom, left, right): "0.5, 1F3864" or "0.5, 1F3864, Double, 4". "" for none.
Private Function BorderCell(ByVal sx As Object, ByVal own As String, ByVal side As String) As String
    Dim pp As Variant, tg As String, v As String, col As String, s As String, sp As String
    For Each pp In ChainP(sx, own)
        tg = TagOf(Seg(pp, "<w:pBdr>", "</w:pBdr>"), "w:" & side)
        If Len(tg) > 0 Then Exit For
    Next
    If Len(tg) = 0 Then Exit Function
    v = AttrOf(tg, "w:val")
    If v = "nil" Or v = "none" Then Exit Function
    If Len(AttrOf(tg, "w:sz")) > 0 Then s = GNum(Val(AttrOf(tg, "w:sz")) / 8) Else s = "0.5"
    col = UCase$(AttrOf(tg, "w:color"))
    If Len(col) = 0 Or col = "AUTO" Then col = "Automatic"
    s = s & ", " & col
    Select Case v
        Case "double": s = s & ", Double"
        Case "dotted": s = s & ", Dotted"
        Case "dashed": s = s & ", Dashed"
        Case "dotDash": s = s & ", Dash dot"
        Case "dotDotDash": s = s & ", Dash dot dot"
        Case "triple": s = s & ", Triple"
        Case "thick": s = s & ", Thick"
        Case Else: BorderCell = s: Exit Function
    End Select
    sp = AttrOf(tg, "w:space")
    If Len(sp) > 0 And sp Like String$(Len(sp), "#") Then s = s & ", " & sp
    BorderCell = s
End Function

' The paragraph's shading: its fill in hex, "" for none.
Private Function ShadeCell(ByVal sx As Object, ByVal own As String) As String
    Dim pp As Variant, tg As String, f As String
    For Each pp In ChainP(sx, own)
        tg = TagOf(pp, "w:shd")
        If Len(tg) > 0 Then Exit For
    Next
    If Len(tg) = 0 Then Exit Function
    f = UCase$(AttrOf(tg, "w:fill"))
    If Len(f) > 0 And f <> "AUTO" Then ShadeCell = f
End Function

' The 16 values a style sets itself (style_extras.read; Theme font and Linked style are left out, as the app leaves them
' for a style it learns from a file). Only what the style's own XML says; nothing through its base.
Private Sub OwnValues(ByVal row As Object, ByVal keys As Object, ByVal own As String, ByVal isPara As Boolean)
    Dim r As String, pp As String, tg As String, v As String, n As Long
    r = Seg(own, "<w:rPr>", "</w:rPr>")
    pp = Seg(own, "<w:pPr>", "</w:pPr>")
    tg = TagOf(r, "w:strike"): If Len(tg) > 0 Then Prop row, keys, "Strikethrough", "strike", IsOn(tg)
    tg = TagOf(r, "w:dstrike"): If Len(tg) > 0 Then Prop row, keys, "Double strikethrough", "dstrike", IsOn(tg)
    tg = TagOf(r, "w:vertAlign")
    If Len(tg) > 0 Then
        v = AttrOf(tg, "w:val")
        If v = "superscript" Then Prop row, keys, "Superscript or subscript", "vert_align", "Superscript"
        If v = "subscript" Then Prop row, keys, "Superscript or subscript", "vert_align", "Subscript"
    End If
    v = AttrOf(TagOf(r, "w:spacing"), "w:val")
    If Not IsEmpty(NumOf(v, 20)) Then Prop row, keys, "Character spacing (pt)", "char_spacing", NumOf(v, 20)
    v = AttrOf(TagOf(r, "w:kern"), "w:val")
    If Not IsEmpty(NumOf(v, 2)) Then Prop row, keys, "Kerning from (pt)", "kern", NumOf(v, 2)
    tg = TagOf(r, "w:shd")
    If Len(tg) > 0 Then
        v = UCase$(AttrOf(tg, "w:fill"))
        If Len(v) = 0 Or v = "AUTO" Then v = "none"
        Prop row, keys, "Character shading (hex, or none)", "char_shading", v
    End If
    tg = TagOf(r, "w:noProof"): If Len(tg) > 0 Then Prop row, keys, "Do not check spelling", "no_proof", IsOn(tg)
    If isPara Then
        tg = TagOf(pp, "w:outlineLvl")
        v = AttrOf(tg, "w:val")
        If Len(v) > 0 And v Like String$(Len(v), "#") Then
            n = CLng(v)
            If n >= 9 Then
                Prop row, keys, "Outline level", "outline_level", "Body Text"
            Else
                Prop row, keys, "Outline level", "outline_level", "Level " & (n + 1)
            End If
        End If
        tg = TagOf(pp, "w:suppressAutoHyphens"): If Len(tg) > 0 Then Prop row, keys, "No hyphenation", "no_hyphen", IsOn(tg)
        tg = TagOf(pp, "w:contextualSpacing"): If Len(tg) > 0 Then Prop row, keys, "No space between paragraphs of the same style", "contextual", IsOn(tg)
    End If
    tg = TagOf(own, "w:autoRedefine"): If Len(tg) > 0 Then Prop row, keys, "Automatically update", "auto_update", IsOn(tg)
    tg = TagOf(own, "w:locked"): If Len(tg) > 0 Then Prop row, keys, "Locked", "locked", IsOn(tg)
    tg = TagOf(own, "w:qFormat"): If Len(tg) > 0 Then Prop row, keys, "Show in the Styles gallery", "qformat", IsOn(tg)
    tg = TagOf(own, "w:semiHidden"): If Len(tg) > 0 Then Prop row, keys, "Semi-hidden", "semi_hidden", IsOn(tg)
    tg = TagOf(own, "w:unhideWhenUsed"): If Len(tg) > 0 Then Prop row, keys, "Unhide when used", "unhide", IsOn(tg)
    v = AttrOf(TagOf(own, "w:uiPriority"), "w:val")
    If Not IsEmpty(NumOf(v, 1)) Then Prop row, keys, "Order in the gallery", "priority", NumOf(v, 1)
End Sub

' One style as a row for the Styles sheet: the column headers are the app's own (libstyle.py PROPS).
' 1.31.0: sx is the document's style XML (StyleXml); the forms agreed 2026-12-03 are written from it.
Private Function StyleRow(ByVal d As Object, ByVal st As Object, ByVal sx As Object) As Object
    Dim row As Object, keys As Object, pf As Object, f As Object, nm As String, isPara As Boolean, own As String, v As Variant, sd As Variant
    Set row = CreateObject("Scripting.Dictionary")
    Set keys = CreateObject("Scripting.Dictionary")
    On Error Resume Next
    isPara = (st.Type = wdStyleTypeParagraph Or st.Type = 6)
    If sx.Exists("n:" & LCase$(st.NameLocal)) Then own = sx("n:" & LCase$(st.NameLocal))
    If Len(own) > 0 Then
        Select Case AttrOf(Left$(own, InStr(1, own, ">")), "w:type")
            Case "paragraph": isPara = True
            Case "character": isPara = False
        End Select
    End If
    row("Name") = st.NameLocal
    row("Status") = "Draft"
    row("Notes") = "Captured from " & d.Name & " by Stationkeeper Macros, " & Format$(Now, "yyyy-mm-dd")
    Prop row, keys, "Type", "type", IIf(isPara, "Paragraph", "Character")
    nm = "": nm = st.BaseStyle
    Prop row, keys, "Based on", "based_on", nm
    If isPara Then
        nm = "": nm = st.NextParagraphStyle
        If nm <> st.NameLocal Then Prop row, keys, "Next style", "next", nm
    End If
    Set f = st.Font
    Prop row, keys, "Font", "font", f.Name
    Prop row, keys, "Size (pt)", "size", CDbl(f.Size)
    Prop row, keys, "Bold", "bold", CBool(f.Bold)
    Prop row, keys, "Italic", "italic", CBool(f.Italic)
    If f.Underline <> wdUnderlineNone Then Prop row, keys, "Underline", "underline", True
    If f.AllCaps Then Prop row, keys, "All caps", "caps", True
    If f.SmallCaps Then Prop row, keys, "Small caps", "small_caps", True
    If f.Hidden Then Prop row, keys, "Hidden text", "hidden", True
    Prop row, keys, "Color (hex)", "color", HexOf(f.Color)
    If isPara Then
        Set pf = st.ParagraphFormat
        Select Case pf.Alignment
            Case wdAlignParagraphLeft: Prop row, keys, "Alignment", "jc", "Left"
            Case wdAlignParagraphCenter: Prop row, keys, "Alignment", "jc", "Centered"
            Case wdAlignParagraphRight: Prop row, keys, "Alignment", "jc", "Right"
            Case wdAlignParagraphJustify: Prop row, keys, "Alignment", "jc", "Justified"
        End Select
        Prop row, keys, "Space before (pt)", "before", Round(CDbl(pf.SpaceBefore), 2)
        Prop row, keys, "Space after (pt)", "after", Round(CDbl(pf.SpaceAfter), 2)
        Select Case pf.LineSpacingRule
            Case wdLineSpaceExactly
                Prop row, keys, "Line spacing (lines, or pt if exact)", "line", Round(CDbl(pf.LineSpacing), 2)
                Prop row, keys, "Line rule", "line_rule", "Exactly"
            Case wdLineSpaceAtLeast
                Prop row, keys, "Line spacing (lines, or pt if exact)", "line", Round(CDbl(pf.LineSpacing), 2)
                Prop row, keys, "Line rule", "line_rule", "At least"
            Case Else
                Prop row, keys, "Line spacing (lines, or pt if exact)", "line", Round(CDbl(pf.LineSpacing) / 12, 2)
                Prop row, keys, "Line rule", "line_rule", "Multiple"
        End Select
        Prop row, keys, "Left indent (pt)", "left", Round(CDbl(pf.LeftIndent), 2)
        Prop row, keys, "Right indent (pt)", "right", Round(CDbl(pf.RightIndent), 2)
        If pf.FirstLineIndent > 0.05 Then Prop row, keys, "First line (pt)", "first", Round(CDbl(pf.FirstLineIndent), 2)
        If pf.FirstLineIndent < -0.05 Then Prop row, keys, "Hanging (pt)", "hanging", Round(-CDbl(pf.FirstLineIndent), 2)
        If pf.KeepWithNext Then Prop row, keys, "Keep with next", "keep_next", True
        If pf.KeepTogether Then Prop row, keys, "Keep lines together", "keep_lines", True
        If pf.PageBreakBefore Then Prop row, keys, "Page break before", "page_break_before", True
        Prop row, keys, "Widow control", "widow", CBool(pf.WidowControl)
    End If
    If Len(own) > 0 Then
        ' 1.31.0: Tab stops, the borders and Shading as Word shows them (through the base); the agreed forms. Where the
        ' workbook has no such column they are not written (Other Word settings holds the app's older forms, not these).
        If isPara Then
            v = TabsCell(sx, own): If Len(v) > 0 Then row("Tab stops") = v
            For Each sd In Array("top|Border above", "bottom|Border below", "left|Border left", "right|Border right")
                v = BorderCell(sx, own, Split(sd, "|")(0)): If Len(v) > 0 Then row(Split(sd, "|")(1)) = v
            Next
            v = ShadeCell(sx, own): If Len(v) > 0 Then row("Shading (hex, or none)") = v
        End If
        OwnValues row, keys, own, isPara
    End If
    Set row("*keys") = keys
    Set StyleRow = row
End Function

Private Function RowWords(ByVal row As Object) As String
    Dim k As Variant, s As String
    For Each k In row.Keys
        If Left$(k, 1) <> "*" And k <> "Name" And k <> "Status" And k <> "Notes" Then s = s & IIf(Len(s) > 0, "; ", "") & k & ": " & CellText(row(k))
    Next
    RowWords = s
End Function

' The styles to offer: the paragraph styles the document's text is in, and every custom paragraph or character style.
' only: "" for all of them, or names joined with "|".
Private Function StylesToCapture(ByVal d As Object, ByVal only As String) As Collection
    Dim c As New Collection, v As Variant, st As Object, seen As Object
    Set seen = CreateObject("Scripting.Dictionary")
    On Error Resume Next
    If Len(only) > 0 Then
        For Each v In Split(only, "|")
            Set st = Nothing
            Set st = d.Styles(Trim$(v))
            If Not st Is Nothing Then c.Add st
        Next
    Else
        For Each v In SKW_RemapStyleNames(True)
            Set st = Nothing
            Set st = d.Styles(CStr(v))
            If Not st Is Nothing Then seen(LCase$(st.NameLocal)) = True: c.Add st
        Next
        For Each st In d.Styles
            If Not st.BuiltIn And st.InUse And (st.Type = wdStyleTypeParagraph Or st.Type = 6 Or st.Type = wdStyleTypeCharacter) Then
                If Not seen.Exists(LCase$(st.NameLocal)) Then seen(LCase$(st.NameLocal)) = True: c.Add st
            End If
        Next
    End If
    Set StylesToCapture = c
End Function

Private Function OnSheet(ByVal sheet As String, ByVal keyHeader As String) As Object
    Dim d As Object, r As Object
    Set d = CreateObject("Scripting.Dictionary")
    For Each r In SKW_Rows(sheet)
        If r.Exists(LCase$(keyHeader)) Then
            If Len(r(LCase$(keyHeader))) > 0 Then Set d(LCase$(r(LCase$(keyHeader)))) = r
        End If
    Next
    Set OnSheet = d
End Function

' 1.32.0: the style set in use, for Capture's words: "" with no set; else " for the style set X (the template T names it on
' the Templates tab)".
Private Function SetWords(ByVal setName As String, ByVal tpl As String) As String
    If Len(setName) = 0 Then Exit Function
    SetWords = " for the style set " & setName & " (the template " & tpl & " names it on the Templates tab)"
End Function

' ---------------------------------------------------------------------
' 1.52.0: the effort's capture files
' ---------------------------------------------------------------------
' The effort's Stationkeeper Data folder for the document in front: in its folder or up to eight above, else the linked
' effort's; "" when there is none.
Private Function CapDir() As String
    If Len(SKW_CapTestDir) > 0 Then CapDir = SKW_CapTestDir: Exit Function
    If Documents.Count > 0 Then CapDir = SKW_XsDataDir(ActiveDocument)
End Function

Private Function CapGet(ByVal a As Object, ByVal k As String) As String
    On Error Resume Next
    If a.Exists(k) Then CapGet = CStr(a(k))
End Function

' The captures already in one of the files: a Collection of Dictionaries (empty when there is none or it is unreadable).
Public Function SKW_CapItems(ByVal file As String) As Collection
    Dim p As String, data As Object, c As New Collection, a As Variant
    Set SKW_CapItems = c
    p = CapDir()
    If Len(p) = 0 Then Exit Function
    p = p & "\" & file
    On Error Resume Next
    If Len(Dir$(p)) > 0 Then Set data = SKW_Json(SKW_ReadUtf8(p))
    If data Is Nothing Then Exit Function
    If TypeName(data("added")) <> "Collection" Then Exit Function
    For Each a In data("added")
        If IsObject(a) Then c.Add a
    Next
End Function

' When a capture was made, to the thousandth of a second, so two in one second are both taken in.
' The time comes from one reading of the clock (Now and Timer read apart can disagree at the turn of a second).
Private Function CapNow() As String
    Dim t As Double, sec As Long
    t = Timer
    sec = Int(t)
    CapNow = Format$(Date, "yyyy-mm-dd") & " " & Format$(sec \ 3600, "00") & ":" & Format$((sec Mod 3600) \ 60, "00") & ":" & _
        Format$(sec Mod 60, "00") & "." & Format$(Int((t - sec) * 1000), "000")
End Function

' Adds captures (each the inside of its JSON object, without "document" and "at") to one of the files. "" or why not.
Private Function CapAppend(ByVal file As String, ByVal bodies As Collection) As String
    Dim p As String, t As String, items As String, b As Variant, stamp As String
    p = CapDir()
    If Len(p) = 0 Then CapAppend = CAP_NONE: Exit Function
    p = p & "\" & file
    stamp = ", ""document"": " & Q(ActiveDocument.Name) & ", ""at"": " & Q(CapNow()) & "}"
    For Each b In bodies
        items = items & IIf(Len(items) > 0, ", ", "") & "{" & b & stamp
    Next
    On Error GoTo Fail
    If SKW_CapItems(file).Count > 0 Then t = SKW_ReadUtf8(p)
    Do While Len(t) > 0 And InStr(" " & vbCr & vbLf & vbTab, Right$(t, 1)) > 0
        t = Left$(t, Len(t) - 1)
    Loop
    If Right$(t, 2) = "]}" Then
        t = Left$(t, Len(t) - 2) & ", " & items & "]}"
    Else
        t = "{""format"": 1, ""added"": [" & items & "]}"
    End If
    SKW_WriteUtf8 p, t
    Exit Function
Fail:
    CapAppend = "It could not be written (" & Err.Description & "). Nothing was changed."
End Function

' Where captures go, for the Quick Parts window (1.66.0); "" when there is nowhere.
Public Function SKW_CapFolder() As String
    SKW_CapFolder = CapDir()
End Function

' A Quick Part saved from the selection (1.66.0): its line in parts_word.json, which Stationkeeper 4.344.0 takes in. "" or why not.
Public Function SKW_CapPart(ByVal nm As String, ByVal category As String, ByVal kind As String, ByVal part As String, ByVal file As String) As String
    Dim c As New Collection
    c.Add """name"": " & Q(nm) & ", ""category"": " & Q(category) & ", ""kind"": " & Q(kind) & ", ""replaces"": " & Q(part) & ", ""file"": " & Q(file)
    SKW_CapPart = CapAppend(CAP_PARTS, c)
End Function

' A style's row as JSON: its columns and values, in the Styles tab's forms.
Private Function RowJson(ByVal row As Object) As String
    Dim k As Variant, s As String
    For Each k In row.Keys
        If Left$(k, 1) <> "*" And k <> "Name" And k <> "Status" And k <> "Notes" And k <> "Set" Then
            s = s & IIf(Len(s) > 0, ", ", "") & Q(CStr(k)) & ": " & JVal(row(k))
        End If
    Next
    RowJson = "{" & s & "}"
End Function

' The styles already captured for the effort, as "name|set" in lower case.
Private Function StylesCaptured() As Object
    Dim d As Object, a As Variant
    Set d = CreateObject("Scripting.Dictionary")
    For Each a In SKW_CapItems(CAP_STYLES)
        d(LCase$(CapGet(a, "name") & "|" & CapGet(a, "set"))) = True
    Next
    Set StylesCaptured = d
End Function

' The row's Status in brackets, as the list in use holds it; nothing when it has none.
Private Function StatusWords(ByVal hr As Object) As String
    If hr.Exists("status") Then
        If Len(Trim$(CStr(hr("status")))) > 0 Then StatusWords = " (" & Trim$(CStr(hr("status"))) & ")"
    End If
End Function

Public Function SKW_CaptureStylesCheck(ByVal only As String) As String
    Dim d As Object, msg As String, rows As New Collection, st As Object, have As Collection, n As Long, row As Object, wasSaved As Boolean, there As Long, sx As Object
    Dim setName As String, tpl As String, hr As Object, hs As String, took As Object, nTook As Long
    Set SKW_LastReport = Nothing
    SKW_Fixable = 0
    msg = SKW_Begin("Capture styles: reading", False)
    If Len(msg) > 0 Then SKW_CaptureStylesCheck = msg: Exit Function
    If Len(CapDir()) = 0 Then SKW_Finish: SKW_CaptureStylesCheck = CAP_NONE: Exit Function
    Set d = ActiveDocument
    wasSaved = d.Saved
    ' 1.32.0: a style is there when the style set in use has a row of it: its own row, or the name's row with a blank Set.
    Set have = SKW_Rows("Styles")
    Set took = StylesCaptured()
    setName = SKW_StyleSetInUse(d, tpl)
    Set sx = StyleXml(d)
    For Each st In StylesToCapture(d, only)
        Set row = StyleRow(d, st, sx)
        Set hr = SKW_StyleRowFor(have, st.NameLocal, setName)
        If Not hr Is Nothing Then
            there = there + 1
            hs = "": If hr.Exists("set") Then hs = Trim$(hr("set"))
            If Len(setName) = 0 Then
                rows.Add SKW_Row(st.NameLocal, row("Type"), "Already there" & StatusWords(hr), "Left as it is")
            ElseIf Len(hs) = 0 Then
                rows.Add SKW_Row(st.NameLocal, row("Type"), "Already there, in every set" & StatusWords(hr), "Left as it is")
            Else
                rows.Add SKW_Row(st.NameLocal, row("Type"), "Already there for " & hs & StatusWords(hr), "Left as it is")
            End If
        ElseIf took.Exists(LCase$(st.NameLocal & "|" & setName)) Then
            nTook = nTook + 1
            rows.Add SKW_Row(st.NameLocal, row("Type"), "Captured already", "Left as it is")
        Else
            n = n + 1
            rows.Add SKW_Row(st.NameLocal, row("Type"), "Not there", "Captured for the effort" & IIf(Len(setName) > 0, ", set " & setName, "") & ": " & RowWords(row))
        End If
    Next
    If wasSaved And Not d.Saved Then d.Saved = True
    SKW_Finish
    SKW_Fixable = n
    msg = n & " style(s) of this document are not on the effort's styles" & SetWords(setName, tpl) & "; " & there & " already are" & _
        IIf(nTook > 0, " and " & nTook & " are captured already", "") & "."
    SKW_Report "Capture Styles", msg & " A captured style is kept for this effort only: the Stationkeeper app puts it on the effort's styles, in use at once and marked Added from Macro. " & _
        "No Global list is changed. A style already there is never changed. The values are as Word shows them; the ones a style can only set itself (Strikethrough to Order in the gallery) are its own. " & _
        "Tab stops, borders and the choice words are written in the forms agreed with Stationkeeper. " & _
        IIf(Len(setName) > 0, "A style is told apart by its Name and its Set: a style of this set's is there when the set has its own row of it or the name has a row with a blank Set (every set). ", "") & _
        "Changes nothing.", _
        Array("Style", "Type", "On the effort's styles", "What capture does"), rows
    SKW_CaptureStylesCheck = msg
End Function

Public Function SKW_CaptureStylesWrite(ByVal only As String) As String
    Dim d As Object, bodies As New Collection, st As Object, have As Collection, e As String, sx As Object, took As Object
    Dim setName As String, tpl As String, row As Object
    Set SKW_LastReport = Nothing
    If Not SKW_IsAdmin() Then SKW_CaptureStylesWrite = SKW_NotAdminMsg(): Exit Function
    If Documents.Count = 0 Then SKW_CaptureStylesWrite = "Open a document first.": Exit Function
    If Len(CapDir()) = 0 Then SKW_CaptureStylesWrite = CAP_NONE: Exit Function
    Set d = ActiveDocument
    Set have = SKW_Rows("Styles")
    Set took = StylesCaptured()
    setName = SKW_StyleSetInUse(d, tpl)
    Set sx = StyleXml(d)
    For Each st In StylesToCapture(d, only)
        If SKW_StyleRowFor(have, st.NameLocal, setName) Is Nothing And Not took.Exists(LCase$(st.NameLocal & "|" & setName)) Then
            Set row = StyleRow(d, st, sx)
            bodies.Add """name"": " & Q(st.NameLocal) & ", ""set"": " & Q(setName) & ", ""row"": " & RowJson(row)
        End If
    Next
    If bodies.Count = 0 Then SKW_CaptureStylesWrite = "Every one of those styles is already on the effort's styles or captured" & SetWords(setName, tpl) & ". Nothing was written.": Exit Function
    e = CapAppend(CAP_STYLES, bodies)
    If Len(e) > 0 Then SKW_CaptureStylesWrite = e: Exit Function
    SKW_CaptureStylesWrite = bodies.Count & " style(s) captured for the effort" & SetWords(setName, tpl) & "." & CAP_TAKEN
End Function

' Keeps the document's styles that the effort lacks, for this effort only: the Stationkeeper app puts them on the effort's styles, in use at once and marked Added from Macro. Reports first; writes only on a yes. No Global list is changed.
Public Sub CaptureStyles()
    Dim msg As String
    If SKW_IsQuiet() Then Exit Sub
    If Not SKW_AdminGate() Then Exit Sub
    If Documents.Count = 0 Then SKW_Say "Open a document first.": Exit Sub
    SKW_Fixable = 0
    msg = SKW_CaptureStylesCheck("")
    If SKW_Fixable <= 0 Or SKW_LastReport Is Nothing Then SKW_Show msg: Exit Sub
    If MsgBox(msg & vbCr & vbCr & "Capture the " & SKW_Fixable & " style(s) for this effort?" & vbCr & vbCr & _
        "They go on this effort's styles only, marked Added from Macro. The Stationkeeper app may stay open. The report stays open.", vbYesNo + vbQuestion, SKW_APP) <> vbYes Then Exit Sub
    SKW_Say SKW_CaptureStylesWrite("")
End Sub

' ---------------------------------------------------------------------
' Phrases to avoid (the effort's Words to avoid and fix: phrase, level, use instead, why)
' ---------------------------------------------------------------------
Public Function SKW_CapturePhrase(ByVal phrase As String, ByVal level As String, ByVal useInstead As String, ByVal why As String) As String
    Dim bodies As New Collection, e As String, r As Object, a As Variant
    If Not SKW_IsAdmin() Then SKW_CapturePhrase = SKW_NotAdminMsg(): Exit Function
    phrase = Trim$(Replace(Replace(phrase, vbCr, " "), vbTab, " "))
    If Len(phrase) = 0 Then SKW_CapturePhrase = "No phrase was given. Nothing was written.": Exit Function
    If Len(phrase) > 120 Then SKW_CapturePhrase = "That is longer than a phrase (120 characters). Nothing was written.": Exit Function
    If Len(CapDir()) = 0 Then SKW_CapturePhrase = CAP_NONE: Exit Function
    level = IIf(LCase$(Left$(Trim$(level), 1)) = "a", "Avoid", "Banned")
    For Each r In SKW_Rows("Phrases")
        If r.Exists("phrase") Then
            If StrComp(Trim$(r("phrase")), phrase, vbTextCompare) = 0 Then SKW_CapturePhrase = """" & phrase & """ is already on the list in use. Nothing was written.": Exit Function
        End If
    Next
    For Each a In SKW_CapItems(CAP_PHRASES)
        If StrComp(CapGet(a, "phrase"), phrase, vbTextCompare) = 0 Then SKW_CapturePhrase = """" & phrase & """ is captured for the effort already. Nothing was written.": Exit Function
    Next
    bodies.Add """phrase"": " & Q(phrase) & ", ""level"": " & Q(level) & ", ""use_instead"": " & Q(Trim$(useInstead)) & ", ""why"": " & Q(Trim$(why))
    e = CapAppend(CAP_PHRASES, bodies)
    If Len(e) > 0 Then SKW_CapturePhrase = e: Exit Function
    SKW_CapturePhrase = """" & phrase & """ captured for the effort as " & level & "." & CAP_TAKEN
End Function

' Keeps the selected words (or a phrase you type) for this effort's Words to avoid and fix, as Banned or Avoid, with what to use instead and why. In use at once, marked Added from Macro. No Global list is changed.
Public Sub CaptureBannedPhrase()
    Dim ph As String, lv As String, ui As String, wy As String
    If SKW_IsQuiet() Then Exit Sub
    If Not SKW_AdminGate() Then Exit Sub
    On Error Resume Next
    If Documents.Count > 0 Then
        If Selection.Type = wdSelectionNormal And Len(Selection.Range.Text) <= 120 Then ph = Trim$(Replace(Selection.Range.Text, vbCr, " "))
    End If
    On Error GoTo 0
    ph = InputBox("The phrase to capture for this effort's Words to avoid and fix:", "Capture Banned Phrase", ph)
    If Len(Trim$(ph)) = 0 Then Exit Sub
    lv = InputBox("1  Banned" & vbCr & "2  Avoid" & vbCr & vbCr & "Type the number.", "Capture Banned Phrase", "1")
    If Len(lv) = 0 Then Exit Sub
    ui = InputBox("What to use instead (leave it blank for none):", "Capture Banned Phrase", "")
    wy = InputBox("Why (leave it blank for none):", "Capture Banned Phrase", "")
    SKW_Say SKW_CapturePhrase(ph, IIf(lv = "2", "Avoid", "Banned"), ui, wy)
End Sub

' ---------------------------------------------------------------------
' Heading numbering (the Heading numbering sheet: one row per heading style)
' ---------------------------------------------------------------------
' 1.26.0: in the words Word itself shows (column list rule 6). The older words are still read (SKW_SameChoice).
Private Function FmtOf(ByVal ns As Long) As String
    Select Case ns
        Case wdListNumberStyleArabic: FmtOf = "1, 2, 3"
        Case wdListNumberStyleUppercaseRoman: FmtOf = "I, II, III"
        Case wdListNumberStyleLowercaseRoman: FmtOf = "i, ii, iii"
        Case wdListNumberStyleUppercaseLetter: FmtOf = "A, B, C"
        Case wdListNumberStyleLowercaseLetter: FmtOf = "a, b, c"
        Case wdListNumberStyleBullet: FmtOf = "Bullet"
    End Select
End Function

' The document's numbering for Heading 1 to 9: rows for the sheet. A heading that is not numbered, or numbered
' in a format the sheet has no word for, is left out and named in skipped.
Private Function HeadingRows(ByVal d As Object, ByRef skipped As String) As Collection
    Dim c As New Collection, i As Long, st As Object, lt As Object, lv As Object, row As Object, f As String, n As Long
    On Error Resume Next
    For i = 1 To 9
        Set st = Nothing: Set lt = Nothing: Set lv = Nothing
        Set st = d.Styles(-1 - i)
        Set lt = st.ListTemplate
        If lt Is Nothing Then
            skipped = skipped & "; " & st.NameLocal & " (not numbered in this document)"
        Else
            n = st.ListLevelNumber
            If n < 1 Then n = i
            Set lv = lt.ListLevels(n)
            f = FmtOf(lv.NumberStyle)
            If Len(f) = 0 Then
                skipped = skipped & "; " & st.NameLocal & " (a number format the sheet has no word for)"
            Else
                Set row = CreateObject("Scripting.Dictionary")
                row("Name") = st.NameLocal
                row("Style") = st.NameLocal
                row("Fmt") = f
                row("Text") = lv.NumberFormat
                row("Number at") = Round(CDbl(lv.NumberPosition) / 72, 2)
                row("Text at") = Round(CDbl(lv.TextPosition) / 72, 2)
                c.Add row
            End If
        End If
    Next
    Set HeadingRows = c
End Function

Public Function SKW_CaptureHeadingsCheck() As String
    Dim d As Object, msg As String, rows As New Collection, have As Object, row As Object, r As Object, skipped As String, n As Long, k As Variant
    Dim diff As String, wasSaved As Boolean, nNew As Long, same As Boolean
    Set SKW_LastReport = Nothing
    SKW_Fixable = 0
    msg = SKW_Begin("Capture heading numbering: reading", False)
    If Len(msg) > 0 Then SKW_CaptureHeadingsCheck = msg: Exit Function
    If Len(CapDir()) = 0 Then SKW_Finish: SKW_CaptureHeadingsCheck = CAP_NONE: Exit Function
    Set d = ActiveDocument
    wasSaved = d.Saved
    Set have = OnSheet("Heading numbering", "Style")
    For Each row In HeadingRows(d, skipped)
        If have.Exists(LCase$(row("Style"))) Then
            Set r = have(LCase$(row("Style")))
            diff = ""
            For Each k In Array("Fmt", "Text", "Number at", "Text at")
                If k = "Fmt" Then
                    same = SKW_SameChoice("Heading numbering", "Fmt", row(k), r(LCase$(k)))
                Else
                    same = (CellText(row(k)) = CellText(IIf(IsNumeric(r(LCase$(k))) And k <> "Text", Val(r(LCase$(k))), r(LCase$(k)))))
                End If
                If Not same Then
                    diff = diff & IIf(Len(diff) > 0, "; ", "") & k & ": " & r(LCase$(k)) & " becomes " & CellText(row(k))
                End If
            Next
            If Len(diff) > 0 Then
                n = n + 1
                rows.Add SKW_Row(row("Style"), "Differs", diff)
            Else
                rows.Add SKW_Row(row("Style"), "The same", "")
            End If
        Else
            nNew = nNew + 1
            rows.Add SKW_Row(row("Style"), "Not on the list in use", "Added: " & RowWords(row))
        End If
    Next
    If wasSaved And Not d.Saved Then d.Saved = True
    SKW_Finish
    SKW_Fixable = n + nNew
    msg = n & " heading level(s) are numbered differently in this document than in the heading numbering in use, and " & nNew & " are not in it." & _
        IIf(Len(skipped) > 0, " Left out: " & Mid$(skipped, 3) & ".", "")
    SKW_Report "Capture Heading Numbering", msg & " Capturing keeps this document's numbering for this effort only: the Stationkeeper app puts it on the effort's heading numbering, " & _
        "in use at once and marked Added from Macro. No Global list is changed. Changes nothing.", Array("Heading style", "Against the numbering in use", "What capture does"), rows
    SKW_CaptureHeadingsCheck = msg
End Function

Public Function SKW_CaptureHeadingsWrite() As String
    Dim d As Object, rows As Collection, row As Object, e As String, skipped As String, lv As String, bodies As New Collection
    Set SKW_LastReport = Nothing
    If Not SKW_IsAdmin() Then SKW_CaptureHeadingsWrite = SKW_NotAdminMsg(): Exit Function
    If Documents.Count = 0 Then SKW_CaptureHeadingsWrite = "Open a document first.": Exit Function
    If Len(CapDir()) = 0 Then SKW_CaptureHeadingsWrite = CAP_NONE: Exit Function
    Set d = ActiveDocument
    Set rows = HeadingRows(d, skipped)
    If rows.Count = 0 Then SKW_CaptureHeadingsWrite = "No heading in this document is numbered in a way the list can hold. Nothing was written.": Exit Function
    For Each row In rows
        lv = lv & IIf(Len(lv) > 0, ", ", "") & "{""style"": " & Q(row("Style")) & ", ""fmt"": " & Q(row("Fmt")) & ", ""text"": " & Q(row("Text")) & _
            ", ""number_at"": " & JVal(row("Number at")) & ", ""text_at"": " & JVal(row("Text at")) & "}"
    Next
    bodies.Add """levels"": [" & lv & "]"
    e = CapAppend(CAP_HEADINGS, bodies)
    If Len(e) > 0 Then SKW_CaptureHeadingsWrite = e: Exit Function
    SKW_CaptureHeadingsWrite = rows.Count & " heading level(s) captured for the effort." & CAP_TAKEN
End Function

' Compares the document's heading numbering (Heading 1 to 9: format, text, positions) with the heading numbering in use, then keeps the document's numbering for this effort on a yes: in use at once, marked Added from Macro. No Global list is changed.
Public Sub CaptureHeadingNumbering()
    Dim msg As String
    If SKW_IsQuiet() Then Exit Sub
    If Not SKW_AdminGate() Then Exit Sub
    If Documents.Count = 0 Then SKW_Say "Open a document first.": Exit Sub
    SKW_Fixable = 0
    msg = SKW_CaptureHeadingsCheck()
    If SKW_Fixable <= 0 Or SKW_LastReport Is Nothing Then SKW_Show msg: Exit Sub
    If MsgBox(msg & vbCr & vbCr & "Capture this document's heading numbering for this effort?" & vbCr & vbCr & _
        "It goes on this effort's heading numbering only, marked Added from Macro. The Stationkeeper app may stay open. The report stays open.", vbYesNo + vbQuestion, SKW_APP) <> vbYes Then Exit Sub
    SKW_Say SKW_CaptureHeadingsWrite()
End Sub
