Attribute VB_Name = "SKP_TeCopy"
' =====================================================================
' Stationkeeper Tools for PowerPoint: the Technical Edit window's one copy (1.72.0; LD-3).
'   SKP_TcStart     the copy every fix goes into, "<deck> - edited <date>.pptx" beside the deck. The deck itself is never changed.
'   SKP_TcChange    one change of words: only the letters that differ are touched, so bold, color and size stay as they were
'   SKP_TcComment   the slide's one comment, with every word changed on it, old and new (PowerPoint has no tracked changes)
'   SKP_TcList      every change by slide in "<copy> - changes.xlsx" beside the copy
' =====================================================================
Option Explicit

Private Const COPY_PAT As String = "^(.+) - edited \d{4}-\d\d-\d\d(?: \(\d+\))?\.pptx$"
Private Const HEAD_PAT As String = "^Technical edit: (\d+) words? changed, (\d+) marks?\."
Private Const LIST_COLS As String = "Slide|Slide title|Where|Kind|Was|Now|Words or format"
Private Const LONGEST As Long = 8000           ' letters in one comment; the list has them all

Private Function Rx(ByVal pat As String) As Object
    Set Rx = CreateObject("VBScript.RegExp")
    Rx.ignoreCase = True
    Rx.Pattern = pat
End Function

Public Function SKP_TcIsCopy(ByVal nm As String) As Boolean
    SKP_TcIsCopy = Rx(COPY_PAT).Test(nm)
End Function

' The name, without its ending, of the deck a copy was made from; a deck's own name when it is no copy.
Public Function SKP_TcStem(ByVal nm As String) As String
    If SKP_TcIsCopy(nm) Then SKP_TcStem = Rx(COPY_PAT).Execute(nm)(0).SubMatches(0) Else SKP_TcStem = SKW_Stem(nm)
End Function

' Why a deck cannot have a copy beside it, or "".
Public Function SKP_TcWhyNot(ByVal p As Object) As String
    If Len(p.Path) = 0 Then SKP_TcWhyNot = "Save the deck first, so its edited copy has a folder to go in.": Exit Function
    If LCase$(Left$(p.FullName, 4)) = "http" Then SKP_TcWhyNot = "The deck is opened from the web. Open it from the synced folder (or save a local copy) first."
End Function

' A copy's day and its number that day (none is 1), to put copies in the order they were made.
Private Function DayKey(ByVal nm As String) As String
    Dim t As String
    If Not SKP_TcIsCopy(nm) Then Exit Function
    t = Mid$(nm, Len(SKP_TcStem(nm)) + 11)                 ' after " - edited "
    DayKey = Left$(t, 10) & Format$(IIf(Mid$(t, 11, 2) = " (", Val(Mid$(t, 13)), 1), "00000")
End Function

' The edited copy of this deck saved last, beside it: its name, or "".
Public Function SKP_TcEarlier(ByVal p As Object) As String
    Dim f As String, st As String
    On Error Resume Next
    st = SKP_TcStem(p.Name)
    f = Dir$(p.Path & "\" & st & " - edited *.pptx")
    Do While Len(f) > 0
        If SKP_TcIsCopy(f) And StrComp(f, p.Name, vbTextCompare) <> 0 And StrComp(SKP_TcStem(f), st, vbTextCompare) = 0 Then
            If DayKey(f) > DayKey(SKP_TcEarlier) Then SKP_TcEarlier = f
        End If
        f = Dir$
    Loop
End Function

' Saves the copy and opens it in a window. Returns "" and the copy in c, or why not. A file already there is never written over.
Public Function SKP_TcStart(ByVal p As Object, ByRef c As Object) As String
    Dim t As String, n As Long, base As String
    Set c = Nothing
    SKP_TcStart = SKP_TcWhyNot(p)
    If Len(SKP_TcStart) > 0 Then Exit Function
    base = p.Path & "\" & SKP_TcStem(p.Name) & " - edited " & Format$(Now, "yyyy-mm-dd")
    t = base & ".pptx"
    n = 1
    On Error GoTo Fail
    Do While Len(Dir$(t)) > 0
        n = n + 1
        t = base & " (" & n & ").pptx"
    Loop
    SKW_Status "Saving the copy to edit..."
    p.SaveCopyAs t, 24                                    ' ppSaveAsOpenXMLPresentation
    Set c = p.Application.Presentations.Open(FileName:=t, ReadOnly:=0, Untitled:=0, WithWindow:=-1)
    Exit Function
Fail:
    SKP_TcStart = "The copy could not be made (" & Err.Description & "), so nothing was fixed."
End Function

' ---------------------------------------------------------------------
' One change
' ---------------------------------------------------------------------
' was, at letter at (from 1) of the text range, becomes now1. sup: from this letter of now1 on (from 0), superscript; -1 for none.
Public Sub SKP_TcChange(ByVal tf As Object, ByVal at As Long, ByVal was As String, ByVal now1 As String, ByVal sup As Long)
    Dim a As Long, z As Long, mid1 As String, tr As Object
    Set tr = tf.TextRange
    Do While a < Len(was) And a < Len(now1)
        If Mid$(was, a + 1, 1) <> Mid$(now1, a + 1, 1) Then Exit Do
        a = a + 1
    Loop
    Do While z < Len(was) - a And z < Len(now1) - a
        If Mid$(was, Len(was) - z, 1) <> Mid$(now1, Len(now1) - z, 1) Then Exit Do
        z = z + 1
    Loop
    mid1 = Mid$(now1, a + 1, Len(now1) - a - z)
    If Len(was) - a - z > 0 Then
        If Len(mid1) = 0 Then tr.Characters(at + a, Len(was) - a - z).Delete Else tr.Characters(at + a, Len(was) - a - z).Text = mid1
    ElseIf Len(mid1) > 0 Then
        If at + a > 1 Then tr.Characters(at + a - 1, 1).InsertAfter mid1 Else tr.Characters(1, 1).InsertBefore mid1
    End If
    If sup >= 0 And sup < Len(now1) Then tf.TextRange.Characters(at + sup, Len(now1) - sup).Font.Superscript = -1
End Sub

' The words around a change, whole: "crew  met" for two spaces, "thermal" for a comma after it. a and z: letters added each side.
Public Sub SKP_TcWhole(ByVal t As String, ByVal at As Long, ByVal n As Long, ByRef a As Long, ByRef z As Long)
    a = 0: z = 0
    Do While at - a > 1 And a < 30
        If InStr(" " & ChrW(160) & vbTab & vbCr & Chr$(11), Mid$(t, at - a - 1, 1)) > 0 Then Exit Do
        a = a + 1
    Loop
    Do While at + n + z <= Len(t) And z < 30
        If InStr(" " & ChrW(160) & vbTab & vbCr & Chr$(11), Mid$(t, at + n + z, 1)) > 0 Then Exit Do
        z = z + 1
    Loop
End Sub

' ---------------------------------------------------------------------
' The comment
' ---------------------------------------------------------------------
' Adds to the slide's one comment: lines (one each word change) and how many words and marks. One with a person's reply is left
' as it is, and another is made.
Public Sub SKP_TcComment(ByVal sld As Object, ByVal lines As String, ByVal nW As Long, ByVal nM As Long)
    Dim c As Object, old As Object, t As String, i As Long, m As Object, nR As Long, n As Long, s As String
    n = sld.Comments.Count
    For i = 1 To n
        Set c = sld.Comments(i)
        If c.Author = "Stationkeeper" Then
            t = Replace(Replace(Replace(c.Text, vbCrLf, vbCr), vbLf, vbCr), Chr$(11), vbCr)
            If Rx(HEAD_PAT).Test(t) Then
                nR = 0
                On Error Resume Next
                nR = c.Replies.Count
                On Error GoTo 0
                If nR = 0 Then Set old = c: Exit For
            End If
        End If
    Next
    If Not old Is Nothing Then
        Set m = Rx(HEAD_PAT).Execute(t)(0)
        nW = nW + CLng(m.SubMatches(0)): nM = nM + CLng(m.SubMatches(1))
        If InStr(t, vbCr) > 0 Then lines = Mid$(t, InStr(t, vbCr) + 1) & IIf(Len(lines) > 0, vbCr, "") & lines
    End If
    s = "Technical edit: " & nW & IIf(nW = 1, " word", " words") & " changed, " & nM & IIf(nM = 1, " mark", " marks") & "."
    If Len(lines) > 0 Then s = s & vbCr & lines
    If Len(s) > LONGEST Then s = Left$(s, InStrRev(s, vbCr, LONGEST)) & "The rest are in the list of changes."
    SKP_SlideComment sld, s                                ' the new one first: were it refused, the old one is still there
    If Not old Is Nothing Then old.Delete
End Sub

' ---------------------------------------------------------------------
' The list
' ---------------------------------------------------------------------
Public Function SKP_TcListPath(ByVal c As Object) As String
    SKP_TcListPath = c.Path & "\" & SKW_Stem(c.Name) & " - changes.xlsx"
End Function

Private Function Cell1(ByVal v As Variant) As Variant
    Dim s As String
    If VarType(v) <> vbString Then Cell1 = v: Exit Function
    s = v
    If Len(s) > 8000 Then s = Left$(s, 8000)
    If Len(s) > 0 Then
        If InStr("=+-@'", Left$(s, 1)) > 0 Then s = "'" & s        ' words, never a formula
    End If
    Cell1 = s
End Function

' Adds rows (each an Array as LIST_COLS) to the copy's list, by slide. Returns "" or why not; nothing is lost then, the caller
' keeps the rows for the next time.
Public Function SKP_TcList(ByVal path As String, ByVal rows As Collection) As String
    Dim xl As Object, wb As Object, ws As Object, a() As Variant, h As Variant, r As Variant, i As Long, j As Long, last As Long, n As Long, fresh As Boolean
    If rows.Count = 0 Then Exit Function
    On Error GoTo Fail
    h = Split(LIST_COLS, "|")
    n = UBound(h) + 1
    ReDim a(1 To rows.Count, 1 To n)
    For Each r In rows
        i = i + 1
        For j = 1 To n
            a(i, j) = Cell1(r(j - 1))
        Next
    Next
    Set xl = CreateObject("Excel.Application")
    xl.DisplayAlerts = False
    fresh = (Len(Dir$(path)) = 0)
    If fresh Then
        Set wb = xl.Workbooks.Add
        Set ws = wb.Worksheets(1)
        ws.Name = "Changes"
        For j = 1 To n
            ws.Cells(1, j).Value = h(j - 1)
        Next
        last = 1
    Else
        Set wb = xl.Workbooks.Open(FileName:=path, UpdateLinks:=0, ReadOnly:=False, AddToMru:=False)
        If wb.ReadOnly Then
            SKP_TcList = "open"
            wb.Close False
            xl.Quit
            Exit Function
        End If
        Set ws = wb.Worksheets(1)
        last = ws.Cells(ws.Rows.Count, 1).End(-4162).Row     ' xlUp
    End If
    ws.Range(ws.Cells(last + 1, 1), ws.Cells(last + rows.Count, n)).Value = a
    last = last + rows.Count
    ws.Range(ws.Cells(1, 1), ws.Cells(last, n)).Sort Key1:=ws.Cells(1, 1), Order1:=1, Header:=1
    If fresh Then
        ws.Rows(1).Font.Bold = True
        For j = 1 To n
            ws.Columns(j).ColumnWidth = CLng(Split("7|34|14|26|40|40|16", "|")(j - 1))
            ws.Columns(j).WrapText = True
        Next
        ws.Range(ws.Cells(1, 1), ws.Cells(last, n)).AutoFilter
        wb.SaveAs path, 51
    Else
        wb.Save
    End If
    wb.Close False
    xl.Quit
    Exit Function
Fail:
    SKP_TcList = Err.Description
    If Len(SKP_TcList) = 0 Then SKP_TcList = "Excel stopped"
    On Error Resume Next
    wb.Close False
    xl.Quit
End Function
