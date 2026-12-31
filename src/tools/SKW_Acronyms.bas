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
' 1.36.0 (M-FU2): the First Use window's volume and findings
Private mFuItems As Collection
Private mFuVol As String
Private mFuFile As String
Private mFuVols As String
Private mFuDoc As Object
' 1.37.0 (M-XS): Not a term here and Add to exclusion list on selected text
Private Const XS_FILE As String = "not_here_word.json"
Private Const XS_DATA As String = "\Stationkeeper Data"
Private Const XS_NO_SEL As String = "Select the words first (in the text), then choose again."
Private Const TF_NONE As String = "No effort is linked, so there are no right forms to check. Link the effort's folder from the Stationkeeper menu (Link the effort's folder...), then run this again."   ' 1.46.0 (M-TF): module constants must sit above the first procedure

' Lists every acronym in the typed text with its count, where it is first used in running text (from the first Heading 1 on; not tables, headings, captions or the table of contents), whether it is spelled out there as "Words (ACR)", and its meaning from the team list (the Acronyms sheet, or an acronym list exported from the Stationkeeper app: setting AcronymList). The document's own list tables (Acronyms, Units and the like) are left out. Text only: pictures are not read. Changes nothing.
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
            If Len(r("acronym")) > 0 Then SKW_AddTermForms m, r("acronym"), IIf(r.Exists("definition"), r("definition"), "")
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
                If Len(t) > 0 Then
                    If cd > 0 Then SKW_AddTermForms m, t, Trim$(CStr(v(r, cd))) Else SKW_AddTermForms m, t, ""
                End If
            Next
        End If
    End If
Done:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    If Not xl Is Nothing Then xl.Quit
End Sub

' =====================================================================
' 1.38.0 (M-CF, with Stationkeeper 4.204.0 CF-A and 4.206.0 FL-A; his answers of 2026-12-16, CF1 "Any separator, same
' letters" and CF2 "Skip list tables by their heading"). Word reads a term cell as the app does, and Acronym Quick
' Check leaves out the document's own list tables.
' =====================================================================

' The forms typed in one term cell, the main term first: "DEV (Dev)", and "DEV/Dev", "DEV, Dev", "DEV; Dev",
' "DEV or Dev", "DEV | Dev" or a line break between them when every piece has the same letters once case, periods,
' hyphens, ampersands and spaces are set aside. Any other cell is one term as typed (A/C, C2/C4, CDRL/CDRLs, S/S).
Public Function SKW_TermForms(ByVal cell As String) As Collection
    Dim out As New Collection, s As String, i As Long, prim As String, inside As String, pcs As Collection, k As String
    s = Trim$(Replace(Replace(cell, vbTab, " "), Chr$(160), " "))
    Set SKW_TermForms = out
    If Len(s) = 0 Then Exit Function
    If Right$(s, 1) = ")" Then
        i = InStrRev(s, "(")
        If i > 2 Then
            inside = Mid$(s, i + 1, Len(s) - i - 1)
            prim = Trim$(Left$(s, i - 1))
            If Mid$(s, i - 1, 1) = " " And Len(prim) > 0 And Len(Trim$(inside)) > 0 And InStr(inside, "(") = 0 And InStr(inside, ")") = 0 Then
                Set pcs = CfPieces(Replace(inside, "/ ", Chr$(1)), False)
                If CfLooksTerm(prim) And pcs.Count > 0 And CfAllTerms(pcs) Then
                    out.Add prim
                    For i = 1 To pcs.Count
                        If pcs(i) <> prim Then out.Add pcs(i)
                    Next
                Else
                    out.Add s                     ' "Statement of Work (SOW)" is one cell as typed
                End If
                Exit Function
            End If
        End If
    End If
    Set pcs = CfPieces(s, True)
    If pcs.Count >= 2 And CfAllTerms(pcs) Then
        k = CfLetters(pcs(1))
        For i = 2 To pcs.Count
            If CfLetters(pcs(i)) <> k Then k = ""
        Next
        If Len(k) > 0 Then
            Set SKW_TermForms = pcs
            Exit Function
        End If
    End If
    out.Add s
End Function

' Puts each form of a term cell in the list with the cell's meaning (a form already there keeps its own).
Public Sub SKW_AddTermForms(ByVal m As Object, ByVal cell As String, ByVal meaning As String)
    Dim f As Variant
    For Each f In SKW_TermForms(cell)
        If Not m.Exists(f) Then m(f) = meaning
    Next
End Sub

' The pieces of a cell, trimmed, blanks and repeats dropped. all: every separator of a term cell (a line break, a
' slash, a semicolon, a comma, a bar, the word or); else the separators inside "( )" (a slash only before a space).
Private Function CfPieces(ByVal s As String, ByVal all As Boolean) As Collection
    Dim out As New Collection, a As Variant, x As String, i As Long, seen As Boolean
    s = Replace(Replace(Replace(s, "|", Chr$(1)), ";", Chr$(1)), ",", Chr$(1))
    s = Replace(s, " or ", Chr$(1))
    If all Then s = Replace(Replace(Replace(Replace(Replace(s, vbCrLf, Chr$(1)), vbCr, Chr$(1)), vbLf, Chr$(1)), Chr$(11), Chr$(1)), "/", Chr$(1))
    For Each a In Split(s, Chr$(1))
        x = Trim$(a)
        If Not all Then
            Do While Left$(x, 1) = "(": x = Trim$(Mid$(x, 2)): Loop
            Do While Right$(x, 1) = ")": x = Trim$(Left$(x, Len(x) - 1)): Loop
        End If
        If Len(x) > 0 Then
            seen = False
            For i = 1 To out.Count
                If out(i) = x Then seen = True
            Next
            If Not seen Then out.Add x
        End If
    Next
    Set CfPieces = out
End Function

Private Function CfAllTerms(ByVal pcs As Collection) As Boolean
    Dim i As Long
    For i = 1 To pcs.Count
        If Not CfLooksTerm(pcs(i)) Then Exit Function
    Next
    CfAllTerms = True
End Function

Private Function CfLetter(ByVal ch As String) As Boolean
    Dim w As Long
    w = AscW(ch)
    CfLetter = (ch Like "[A-Za-z]") Or (w >= 880 And w <= 1023 And LCase$(ch) <> UCase$(ch))
End Function

' A short form, as the app tells one (alt_forms.looks_like_term): no spaces, at most 16 characters, and a capital,
' a digit or a symbol in it.
Private Function CfLooksTerm(ByVal s As String) As Boolean
    Dim i As Long, ch As String, w As Long, ok As Boolean, cap As Boolean, other As Boolean
    s = Trim$(s)
    If Len(s) < 1 Or Len(s) > 16 Then Exit Function
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1): w = AscW(ch)
        ok = (ch Like "[A-Za-z0-9]") Or (w >= 880 And w <= 1023)
        If i > 1 Then ok = ok Or InStr("&/-.+", ch) > 0 Or w = 176 Or w = 181
        If Not ok Then Exit Function
        If (ch Like "[A-Z0-9]") Or (CfLetter(ch) And ch <> LCase$(ch)) Then cap = True
        If Not CfLetter(ch) Then other = True
    Next
    CfLooksTerm = cap Or other
End Function

' A term's letters and digits, case set aside: TT&C, TTC and T.T.C. all give "ttc".
Private Function CfLetters(ByVal s As String) As String
    Dim i As Long, ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If (ch Like "[0-9]") Or CfLetter(ch) Then CfLetters = CfLetters & LCase$(ch)
    Next
End Function

' True when a table's top row names a list, as the app tells one (listtables.is_head): Acronym or Abbreviation
' anywhere in it; Unit, Symbol or Measurement only in a cell of list words only that is the whole top row ("Units of
' Measure", "List of Symbols") or the term column (first, or after a number column) followed by a meaning column
' ("Unit | Meaning"). "Unit Price", "Item | Unit | Qty" and "Parameter | Measurement" are not lists.
Public Function SKW_IsListHead(ByVal cells As Collection) As Boolean
    Dim c As Variant, w As Variant, all As String, i As Long, j As Long, nFull As Long, lone As String, nxt As String, ok As Boolean
    Const NUMW As String = "||no|no.|#|number|num|item no.|s/n|"
    Const SAYSW As String = "|definition|definitions|meaning|meanings|description|descriptions|name|full name|stands for|long form|expansion|explanation|term|full term|spelled out|unit name|"
    For Each c In cells
        all = all & " " & CfWords(CStr(c), False)
        If Len(Trim$(CStr(c))) > 0 Then nFull = nFull + 1: lone = CStr(c)
    Next
    For Each w In Split(Trim$(all), " ")
        If Len(w) > 0 And InStr("|acronym|acronyms|abbreviation|abbreviations|", "|" & w & "|") > 0 Then SKW_IsListHead = True: Exit Function
    Next
    If nFull = 1 Then
        If CfListy(lone) Then SKW_IsListHead = True
        Exit Function
    End If
    For i = 1 To cells.Count
        If CfListy(CStr(cells(i))) Then
            ok = True
            For j = 1 To i - 1
                If InStr(NUMW, "|" & LCase$(Trim$(CStr(cells(j)))) & "|") = 0 Then ok = False
            Next
            nxt = ""
            For j = i + 1 To cells.Count
                If Len(Trim$(CStr(cells(j)))) > 0 Then nxt = CfWords(CStr(cells(j)), True): Exit For
            Next
            SKW_IsListHead = ok And InStr(SAYSW, "|" & nxt & "|") > 0 And Len(nxt) > 0
            Exit Function
        End If
    Next
End Function

' A cell of list words only, with Unit, Symbol, Measurement, Acronym or Abbreviation in it.
Private Function CfListy(ByVal c As String) As Boolean
    Dim w As Variant, x As String, any_ As Boolean
    Const LISTW As String = "|acronym|acronyms|abbreviation|abbreviations|unit|units|symbol|symbols|measurement|measurements|"
    Const GLUEW As String = "|of|and|or|&|/|list|lists|the|table|used|measure|measures|"
    x = CfWords(c, True)
    If Len(x) = 0 Then Exit Function
    For Each w In Split(x, " ")
        If Len(w) > 0 Then
            If InStr(LISTW, "|" & w & "|") > 0 Then
                any_ = True
            ElseIf InStr(GLUEW, "|" & w & "|") = 0 Then
                Exit Function
            End If
        End If
    Next
    CfListy = any_
End Function

' A cell's words in lower case, one space between. keep: & and / are words of their own and other marks stay with
' their word ("No." is not a list word); else only letters and digits are kept.
Private Function CfWords(ByVal s As String, ByVal keep As Boolean) As String
    Dim i As Long, ch As String, out As String
    s = LCase$(s)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If keep Then
            If InStr(" ,:;()" & vbTab & vbCr & vbLf & Chr$(7) & Chr$(11) & Chr$(160), ch) > 0 Then
                ch = " "
            ElseIf ch = "&" Or ch = "/" Then
                ch = " " & ch & " "
            End If
        ElseIf Not ((ch Like "[a-z0-9]") Or CfLetter(ch)) Then
            ch = " "
        End If
        out = out & ch
    Next
    Do While InStr(out, "  ") > 0: out = Replace(out, "  ", " "): Loop
    CfWords = Trim$(out)
End Function

' True when the place f sits in one of the document's own list tables (its top row names a list); kept per table.
Private Function CfInListTable(ByVal f As Object, ByVal seen As Object) As Boolean
    Dim tb As Object, c As Object, k As String, top As New Collection, t As String
    On Error GoTo none
    If Not f.Information(wdWithInTable) Then Exit Function
    Set tb = f.Tables(1)
    k = CStr(tb.Range.Start)
    If Not seen.Exists(k) Then
        For Each c In tb.Range.Cells
            If c.RowIndex > 1 Then Exit For
            t = c.Range.Text
            If Len(t) >= 2 Then t = Left$(t, Len(t) - 2)
            top.Add t
        Next
        seen(k) = SKW_IsListHead(top)
    End If
    CfInListTable = seen(k)
    Exit Function
none:
    CfInListTable = False
End Function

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

' 1.39.0 (app 4.210.0): a mixed-case word is a term as the app finds one: DoD, PhD, DoDAF and PoP, SoW, DoE (not a slip
' of the keys such as ThE or AnD), or short capitalised pieces joined: ConMon, DevSecOps, FedRAMP (not PowerPoint or
' JavaScript, a piece too long, nor a name such as McKay, DeVos, LaRue or MacBook).
Public Function MixedTerm(ByVal t As String) As Boolean
    Const SLIPS As String = "|the|and|for|but|not|you|are|was|has|had|his|her|its|our|can|all|one|any|she|him|who|how|why|yes|may|new|now|out|see|two|use|get|own|off|too|few|did|per|via|yet|nor|"
    Const NAMES As String = "|Mc|Mac|De|Di|Da|Du|Del|La|Le|Lo|Van|Von|Ten|Ter|St|"
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.IgnoreCase = False
    re.Pattern = "^([A-Z][a-z]?[A-Z][A-Za-z]{0,2}[A-Z]|[A-Z][a-z][A-Z])$"
    If re.Test(t) Then
        MixedTerm = (t <> UCase$(t)) And InStr(SLIPS, "|" & LCase$(t) & "|") = 0
        Exit Function
    End If
    re.Pattern = "^(([A-Z][a-z]{1,3}){2,4}|([A-Z][a-z]{1,3}){1,3}[A-Z]{2,6})$"
    If Not re.Test(t) Then Exit Function
    re.Pattern = "^[A-Z][a-z]*"
    MixedTerm = InStr(NAMES, "|" & re.Execute(t)(0).Value & "|") = 0
End Function

' 1.39.0 (app 4.210.0): a hyphenated name is a term (Wi-Fi, No-Op) unless it is a prefix before an ordinary word: Re-Do
' and Co-Op (redo and coop are words), Pre-Bid (bid is one; a piece of two letters such as Op is not checked).
Public Function HyphenTerm(ByVal t As String) As Boolean
    Const PREFIXES As String = "|re|co|un|de|in|on|no|to|up|pre|non|mid|sub|bi|tri|ex|by|at|as|so|do|go|of|or|an|if|is|it|my|we|he|us|be|add|all|one|two|off|out|set|top|end|low|new|old|big|day|run|per|"
    Dim i As Long, first As String, rest As String
    i = InStr(t, "-")
    If i < 2 Then Exit Function
    first = Left$(t, i - 1): rest = Mid$(t, i + 1)
    HyphenTerm = True
    If InStr(PREFIXES, "|" & LCase$(first) & "|") = 0 Then Exit Function
    If Application.CheckSpelling(LCase$(first & rest)) Then HyphenTerm = False: Exit Function
    If Len(rest) >= 3 Then
        If Application.CheckSpelling(LCase$(rest)) Then HyphenTerm = False
    End If
End Function

Public Function SKW_AcronymQuickCheck() As String
    Dim d As Object, msg As String, list As Object, ign As Collection, f As Object, t As String, info As Object, k As Variant
    Dim rows As New Collection, lastStart As Long, inTable As Boolean, heading As Boolean, e As Variant, n As Long
    Dim nTerms As Long, nNotDef As Long, nUnknown As Long, firstPg As String, defFirst As String, onList As String
    Dim textStart As Long, lists As Object, nList As Long, pass As Long, ok As Boolean, g As Object, nOnce As Long
    Dim running As Boolean, need As Long, nBelow As Long
    need = Val(SKW_Setting("FirstUseNumber", "3"))       ' 1.44.0 (M-FT, app FT-A): uses in the running text before first use
    If need < 1 Or need > 9 Then need = 3
    Set SKW_LastReport = Nothing
    msg = SKW_Begin("Acronym quick check", False)
    If Len(msg) > 0 Then SKW_AcronymQuickCheck = msg: Exit Function
    Set d = ActiveDocument
    Set list = SKW_AcronymList()
    Set ign = SKW_Column("Ignore", "Text")
    Set info = CreateObject("Scripting.Dictionary")
    Set lists = CreateObject("Scripting.Dictionary")    ' 1.38.0 (FL-A): the document's own list tables
    textStart = FuTextStart(d)                   ' 1.35.0 (app 4.194.0, FU2): the cover and title pages never count
    ' term -> Array(count, first page (running text), defined at that first use, defined anywhere, first page anywhere,
    '               where that first use starts, where the first use anywhere starts)
    ' 1.40.0 (app 4.211.0): the passes do not run in the document's order, so the earliest place found is kept.
    For pass = 1 To 5                            ' 1.39.0 (app 4.210.0): passes 2 and 3 find mixed case (DoD, PoP, ConMon), pass 4 No-Op, Wi-Fi
                                                 ' 1.40.0 (app 4.211.0): pass 5 finds plurals (RFPs is a use of RFP)
    Set f = d.Content.Duplicate                  ' Word's wildcard Find refuses {0,n} (run-time error 5560), so the mixed case is two patterns
    With f.Find
        .ClearFormatting
        .Text = Choose(pass, "<[A-Z][A-Z0-9&]{1,9}>", "<[A-Z][a-z]{1,3}[A-Z]>", "<[A-Z][a-z]{1,3}[A-Z][A-Za-z]{1,9}>", "<[A-Z][a-z]{1,2}-[A-Z][a-z]{1,2}>", _
                       "<[A-Z][A-Z0-9&]{1,9}s>")
        .MatchWildcards = True
        .Format = False
        .Forward = True
        .Wrap = wdFindStop
    End With
    lastStart = -1
    Do While f.Find.Execute
        If f.Start = lastStart Then Exit Do
        lastStart = f.Start
        Set g = f.Duplicate
        If pass = 5 Then g.MoveEnd wdCharacter, -1          ' the term without its plural s
        t = g.Text
        Select Case pass
            Case 1, 5: ok = t Like "*[A-Z]*[A-Z]*" And Not IsRoman(t)
            Case 2, 3: ok = MixedTerm(t)
            Case Else: ok = HyphenTerm(t)
        End Select
        If ok And Not SKW_InList(ign, t) Then
            If CfInListTable(g, lists) Then t = "": nList = nList + 1
        Else
            t = ""
        End If
        If Len(t) > 0 Then
            If Not info.Exists(t) Then
                If info.Count >= 2000 Then Exit Do
                info(t) = Array(0, "", "", False, SKW_Page(g), -1, g.Start, 0)
            End If
            e = info(t)
            e(0) = e(0) + 1
            If DefinedHere(d, g) Then e(3) = True
            If g.Start < e(6) Then e(4) = SKW_Page(g): e(6) = g.Start
            inTable = g.Information(wdWithInTable)
            heading = False
            On Error Resume Next
            heading = (g.Paragraphs(1).Format.OutlineLevel <= 9)
            On Error GoTo 0
            If Not inTable And Not heading And g.Start >= textStart Then heading = Not FuRunningText(d, g.Paragraphs(1))
            running = (Not inTable And Not heading And g.Start >= textStart)
            If running Then e(7) = e(7) + 1               ' 1.44.0 (M-FT): uses in the running text
            If running And (Len(e(1)) = 0 Or g.Start < e(5)) Then
                e(1) = SKW_Page(g)
                e(2) = IIf(DefinedHere(d, g), "Yes", "No")
                e(5) = g.Start
            End If
            info(t) = e
        End If
        f.Collapse wdCollapseEnd
        n = n + 1
        If n Mod 200 = 0 Then SKW_Status "Acronym quick check: " & info.Count & " term(s)..."
    Loop
    Next pass
    For Each k In info.Keys
        e = info(k)
        nTerms = nTerms + 1
        firstPg = e(1): defFirst = e(2)
        If Len(firstPg) = 0 Then firstPg = "only outside the running text (first seen page " & e(4) & ")": defFirst = "-"
        If list.Exists(k) Then onList = list(k) Else onList = "": nUnknown = nUnknown + 1
        If e(7) > 0 And e(7) < need Then          ' 1.44.0 (M-FT): below the number, no first use
            nBelow = nBelow + 1
        ElseIf defFirst = "No" Then
            nNotDef = nNotDef + 1
        End If
        If e(0) = 1 Then nOnce = nOnce + 1          ' 1.41.0 (M-UO, app 4.211.1 UO-B): used once, a place to write it out
        rows.Add SKW_Row(k, e(0), firstPg, defFirst & IIf(defFirst = "No" And e(3), " (spelled out later)", ""), _
            IIf(list.Exists(k), "Yes", "No"), onList, IIf(e(0) = 1, "Yes", ""), e(7), IIf(e(7) >= need, "Yes", IIf(e(7) > 0, "No, below " & need, "-")))
    Next
    SKW_Finish
    SKW_Report "Acronym Quick Check (text only)", "Text only: pictures and images are not scanned, so acronyms inside them are not listed. " & _
        "For pictures, customer lists and the master database, use the Stationkeeper app. " & nTerms & " acronym(s); " & nNotDef & _
        " not spelled out at their first use in running text (" & FuStartWords(d, textStart) & "; tables, headings, captions, the table of contents, headers and footers do not count); " & _
        IIf(nList > 0, nList & " place(s) in the document's own list tables (Acronyms, Abbreviations, Units, Symbols) left out; ", "") & _
        nOnce & " used only once (write it out there or keep the acronym: First Use, after the app's check); " & _
        nBelow & " used fewer than " & need & " times in the running text, so no first use (the first-use number: the Stationkeeper setting FirstUseNumber); " & _
        nUnknown & " not on the acronym list (" & list.Count & _
        " meanings from the Acronyms sheet" & IIf(Len(SKW_Setting("AcronymList", "")) > 0, " and the app's export", "") & "). Changes nothing.", _
        Array("Acronym", "Uses", "First use in running text (page)", "Spelled out there", "On the acronym list", "Meaning", "Used once", _
              "Uses in running text", "Needs first use"), rows
    SKW_AcronymQuickCheck = nTerms & " acronym(s), " & nNotDef & " not spelled out at first use, " & nUnknown & " not on the acronym list (text only)."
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

' Opens the First Use form (1.36.0; this name is kept for shortcuts made before).
' The first_use_fixes.json for this document: in the Stationkeeper Data folder of the effort folder it sits in
' (it or one up to eight folders above), else in the linked effort's.
Public Function SKW_FirstUseFile(ByVal d As Object) As String
    SKW_FirstUseFile = FuDataFile(d, "first_use_fixes.json")
End Function

' 1.57.0: a file the app writes to the Stationkeeper Data folder of the effort's folder d is in, or of the linked effort; "" with none.
Private Function FuDataFile(ByVal d As Object, ByVal fileName As String) As String
    Dim fso As Object, f As String, i As Long, info As Object, NM As String
    NM = "\Stationkeeper Data\" & fileName
    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    f = d.Path
    If Len(f) > 0 And LCase$(Left$(f, 4)) <> "http" Then
        For i = 1 To 8
            If Len(f) = 0 Then Exit For
            If fso.FileExists(f & NM) Then FuDataFile = f & NM: Exit Function
            f = fso.GetParentFolderName(f)
        Next
    End If
    Set info = Application.Run("SK_LinkInfo")      ' 1.33.1: only with the menu module; a tools-only template skips it
    If Not info Is Nothing Then
        If Len(info("dataDir")) > 0 Then
            If fso.FileExists(info("dataDir") & "\" & fileName) Then FuDataFile = info("dataDir") & "\" & fileName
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
        Case "once": FuKind = "Used once"           ' 1.41.0 (M-UO, app 4.211.1 UO-B): the app's words
        Case "few": FuKind = "Below the first-use number"     ' 1.44.0 (M-FT, app 4.232.0 FT-A)
        Case "differs": FuKind = "Spelled out differently"
        Case Else: FuKind = k
    End Select
End Function

' 1.44.0 (M-FT, app 4.232.0 FT-A; his answer FT3, "Effort setting, default 3, per volume"): a finding written out at
' each place, Used once or below the first-use number, answered Write it out here or Keep the acronym.
Private Function FuWrites(ByVal x As Object) As Boolean
    Dim k As String
    k = FuGet(x, "kind")
    FuWrites = (k = "once" Or k = "few")
End Function

Private Function FuEsc(ByVal s As String) As String
    FuEsc = SKW_FuFindText(s)
End Function

' 1.40.0 (app 4.211.0): text as Word's Find takes it. The app writes Word's own characters for a line break (11), a
' non-breaking hyphen (30) and a tab, as Range.Text gives them; Find needs its codes for them (^l, ^~, ^t).
Public Function SKW_FuFindText(ByVal s As String) As String
    s = Replace(s, "^", "^^")
    s = Replace(s, Chr$(11), "^l")
    s = Replace(s, Chr$(30), "^~")
    s = Replace(s, vbTab, "^t")
    SKW_FuFindText = s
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
    Dim items As Collection, done As Object
    Set SKW_LastReport = Nothing
    If Documents.Count = 0 Then SKW_ApplyFirstUseFixes = "Open a document first.": Exit Function
    Set d = ActiveDocument
    Set items = Nothing
    msg = FuLoad(d, volume, vname, vol, items, p)
    If Left$(msg, 5) = "VOLS|" Then
        SKW_ApplyFirstUseFixes = "NO|The Stationkeeper app's first-use answers name no volume for " & d.Name & ". Pick its volume on the First Use form, or check this draft on Acronyms > First use in the app."
        Exit Function
    End If
    If Len(msg) > 0 Then SKW_ApplyFirstUseFixes = msg: Exit Function
    Set fixes = New Collection
    For Each fx In items
        If FuGet(fx, "answer") = "fix" Or FuGet(fx, "answer") = "fixed" Then fixes.Add fx   ' fixed: counted as already done where it is
    Next
    If fixes.Count = 0 Then
        SKW_ApplyFirstUseFixes = "NO|No finding of " & vname & " is answered Fix in the Stationkeeper app or on the First Use form (checked " & FuGet(vol, "checked") & ", " & _
            FuGet(vol, "draft") & "). Answer them on Acronyms > First use in the app or on the First Use form, then run this again."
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
                ans = "1"                       ' 1.36.0 (M-FU2): the type-a-number box is gone; one at a time is the First Use form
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
            If done Is Nothing Then Set done = CreateObject("Scripting.Dictionary")
            done(FuGet(fx, "key")) = 1
        End If
    Next
    n = plan.Count - nApplied - nLeft          ' not reached when stopped
    d.TrackRevisions = track
    SKW_Finish
    If Not done Is Nothing Then                 ' 1.36.0 (M-FU2): Fixed in Word, kept for the app
        For Each t In done.Keys
            If Len(t) > 0 Then FuRecord p, vname, CStr(t), "fixed"
        Next
    End If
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

' =====================================================================
' 1.36.0 (M-FU2; app 4.197.0, FU4): one set of first-use answers, in the app or in Word. The app writes every finding
' of a volume with its answer to first_use_fixes.json (format 2):
'   {"format": 2, "volumes": {"<volume>": {"draft", "checked", "findings": [{"key", "term", "definition", "kind",
'     "para", "where", "edits", "answer": "fix" | "leave" | "fixed" | "", "answered": "yyyy-mm-dd hh:nn:ss"}]}}}
' The First Use form writes its answers to first_use_word.json beside it, never to the app's file:
'   {"format": 1, "volumes": {"<volume>": {"answers": {"<key>": {"answer", "at"}}}}}
' The later answer wins. "fixed" is Fixed in Word. A format 1 file (the app before 4.197.0) is still read: its fixes
' are findings answered Fix.
' =====================================================================

' The volume's findings for d, each with its answer. "" when loaded; "NO|why"; "VOLS|" & the volumes (vbTab between)
' when the volume cannot be told from the document's name.
Private Function FuLoad(ByVal d As Object, ByVal volume As String, ByRef vname As String, ByRef vol As Object, _
                        ByRef items As Collection, ByRef p As String) As String
    Dim data As Object, vols As Object, vk As Variant, f As Object, lst As Collection, fmt As String, wa As Object, w As Object
    Dim names As String, x As Object
    Set items = New Collection
    p = SKW_FirstUseFile(d)
    If Len(p) = 0 Then
        FuLoad = "NO|No first-use answers from the Stationkeeper app for this document's effort. In the app, open Acronyms > " & _
            "First use and pick the volume; its findings come here. " & _
            "(Looked in the Stationkeeper Data folder of the effort's folder this document is in, and of the linked effort.)"
        Exit Function
    End If
    On Error GoTo Unreadable
    Set data = SKW_Json(SKW_ReadUtf8(p))
    If data Is Nothing Then GoTo Unreadable
    fmt = FuGet(data, "format")
    If fmt <> "1" And fmt <> "2" Then GoTo Unreadable
    Set vols = data("volumes")
    On Error GoTo 0
    If Len(volume) > 0 Then
        If vols.Exists(volume) Then vname = volume
    Else
        For Each vk In vols.Keys
            If LCase$(FuGet(vols(vk), "draft")) = LCase$(d.Name) Then vname = vk: Exit For
        Next
        If Len(vname) = 0 And vols.Count = 1 Then vname = vols.Keys()(0)
    End If
    If Len(vname) = 0 Then
        For Each vk In vols.Keys
            names = names & IIf(Len(names) > 0, vbTab, "") & vk
        Next
        FuLoad = "VOLS|" & names
        Exit Function
    End If
    Set vol = vols(vname)
    Set wa = FuWordAnswers(p, vname)
    If fmt = "1" Then Set lst = FuList(vol, "fixes") Else Set lst = FuList(vol, "findings")
    For Each f In lst
        Set x = CreateObject("Scripting.Dictionary")
        For Each vk In f.Keys
            If IsObject(f(vk)) Then Set x(vk) = f(vk) Else x(vk) = f(vk)
        Next
        If fmt = "1" Then
            x("answer") = "fix": x("answered") = FuGet(vol, "checked")
            x("key") = FuGet(f, "kind") & "|" & FuGet(f, "term") & "|" & FuNorm(FuGet(f, "where"))
        End If
        x("from") = IIf(Len(FuGet(x, "answer")) > 0, "app", "")
        If wa.Exists(FuGet(x, "key")) Then
            Set w = wa(FuGet(x, "key"))
            If FuGet(w, "at") > FuGet(x, "answered") Or Len(FuGet(x, "answer")) = 0 Then
                x("answer") = FuGet(w, "answer"): x("answered") = FuGet(w, "at"): x("from") = "word"
            End If
        End If
        items.Add x
    Next
    Exit Function
Unreadable:
    FuLoad = "NO|The first-use answers file cannot be read (" & p & "). Open Acronyms > First use in the Stationkeeper app again to write it."
End Function

' The app's key for a finding: kind|term|the words around it, lower case, punctuation but brackets made spaces.
Private Function FuNorm(ByVal s As String) As String
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    re.Pattern = "[^\w\s()]"
    s = LCase$(re.Replace(s, " "))
    re.Pattern = "\s+"
    FuNorm = Trim$(re.Replace(s, " "))
End Function

Private Function FuWordPath(ByVal p As String) As String
    FuWordPath = Left$(p, InStrRev(p, "\")) & "first_use_word.json"
End Function

' The First Use form's answers for the volume: key -> {"answer", "at"}.
Private Function FuWordAnswers(ByVal p As String, ByVal vname As String) As Object
    Dim data As Object, wp As String
    Set FuWordAnswers = CreateObject("Scripting.Dictionary")
    wp = FuWordPath(p)
    On Error GoTo Done
    If Len(Dir$(wp)) = 0 Then Exit Function
    Set data = SKW_Json(SKW_ReadUtf8(wp))
    If data Is Nothing Then Exit Function
    If Not data("volumes").Exists(vname) Then Exit Function
    If TypeName(data("volumes")(vname)("answers")) = "Dictionary" Then Set FuWordAnswers = data("volumes")(vname)("answers")
Done:
End Function

Private Function FuQ(ByVal s As String) As String
    Dim i As Long, c As String, o As String
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        Select Case AscW(c)
            Case 34: o = o & "\"""
            Case 92: o = o & "\\"
            Case 10: o = o & "\n"
            Case 13: o = o & "\r"
            Case 9: o = o & "\t"
            Case 0 To 31: o = o & "\u" & Right$("000" & Hex$(AscW(c)), 4)
            Case Else: o = o & c
        End Select
    Next
    FuQ = """" & o & """"
End Function

' Keeps one answer given in Word, in first_use_word.json beside the app's file. The app's file is never written here.
Private Function FuRecord(ByVal p As String, ByVal vname As String, ByVal k As String, ByVal ans As String) As Boolean
    Dim data As Object, vols As Object, wp As String, vk As Variant, ak As Variant, s As String, a As Object, first As Boolean
    Dim answers As Object, one As Object, firstA As Boolean
    If Len(p) = 0 Or Len(k) = 0 Then Exit Function
    wp = FuWordPath(p)
    On Error Resume Next
    If Len(Dir$(wp)) > 0 Then Set data = SKW_Json(SKW_ReadUtf8(wp))
    On Error GoTo Fail
    Set vols = CreateObject("Scripting.Dictionary")
    If Not data Is Nothing Then
        If TypeName(data("volumes")) = "Dictionary" Then Set vols = data("volumes")
    End If
    If Not vols.Exists(vname) Then
        Set a = CreateObject("Scripting.Dictionary")
        Set a("answers") = CreateObject("Scripting.Dictionary")
        Set vols(vname) = a
    End If
    Set answers = vols(vname)("answers")
    Set one = CreateObject("Scripting.Dictionary")
    one("answer") = ans: one("at") = Format$(Now, "yyyy-mm-dd hh:nn:ss")
    Set answers(k) = one
    s = "{""format"": 1, ""volumes"": {"
    For Each vk In vols.Keys
        s = s & IIf(first, ", ", "") & FuQ(CStr(vk)) & ": {""answers"": {"
        first = True
        Set answers = vols(vk)("answers")
        firstA = False
        For Each ak In answers.Keys
            s = s & IIf(firstA, ", ", "") & FuQ(CStr(ak)) & ": {""answer"": " & FuQ(FuGet(answers(ak), "answer")) & _
                ", ""at"": " & FuQ(FuGet(answers(ak), "at")) & "}"
            firstA = True
        Next
        s = s & "}}"
    Next
    s = s & "}}"
    SKW_WriteUtf8 wp, s
    FuRecord = True
    Exit Function
Fail:
End Function

' ---- The First Use form's steps (frmSKWFirstUse calls these; the tests call them too) ----

' Loads the document's findings. "" when loaded; "VOLS|..." to pick a volume; "NO|why".
Public Function SKW_FuOpen(ByVal volume As String) As String
    Dim vol As Object, vname As String
    Set mFuItems = New Collection
    mFuVol = "": mFuFile = "": mFuVols = ""
    If Documents.Count = 0 Then SKW_FuOpen = "NO|Open a document first.": Exit Function
    Set mFuDoc = ActiveDocument
    SKW_FuOpen = FuLoad(mFuDoc, volume, vname, vol, mFuItems, mFuFile)
    If Left$(SKW_FuOpen, 5) = "VOLS|" Then mFuVols = Mid$(SKW_FuOpen, 6)
    mFuVol = vname
End Function

Public Function SKW_FuVolume() As String
    SKW_FuVolume = mFuVol
End Function

Public Function SKW_FuCount() As Long
    If Not mFuItems Is Nothing Then SKW_FuCount = mFuItems.Count
End Function

' Finding i (from 1): a Dictionary with term, definition, kind, where, edits, answer.
Public Function SKW_FuItem(ByVal i As Long) As Object
    If i >= 1 And i <= SKW_FuCount() Then Set SKW_FuItem = mFuItems(i)
End Function

Public Function SKW_FuKindWords(ByVal i As Long) As String
    If SKW_FuItem(i) Is Nothing Then Exit Function
    SKW_FuKindWords = FuKind(FuGet(SKW_FuItem(i), "kind"))
    ' 1.47.0 (M-AM5, app 4.250.0 AM5; his C43): used but never spelled out in the volume is Missing first use. Such a
    ' finding's fix is its first use alone (one edit); one spelled out later also takes the later words out (two or more)
    If FuGet(SKW_FuItem(i), "kind") = "before" And FuList(SKW_FuItem(i), "edits").Count <= 1 Then SKW_FuKindWords = "Missing first use"
End Function

' 1.41.0 (M-UO, app 4.211.1 UO-B; his answer UO2, 2026-12-16, "Ask each place, no default"): the two buttons' words for
' finding i, as "Accept|Deny" (1.47.0, M-AM5: were Fix and Leave as it is, as in the app 4.250.0; his C41); a Used once
' finding's are Write it out here and Keep the acronym, as in the app.
Public Function SKW_FuButtonWords(ByVal i As Long) As String
    If FuWrites(SKW_FuItem(i)) Then SKW_FuButtonWords = "Write it out here|Keep the acronym" Else SKW_FuButtonWords = "Accept|Deny"
End Function

Public Function SKW_FuAnswerWords(ByVal i As Long) As String
    Dim x As Object, once As Boolean
    Set x = SKW_FuItem(i)
    If x Is Nothing Then Exit Function
    once = FuWrites(x)
    Select Case FuGet(x, "answer")
        Case "fix": SKW_FuAnswerWords = IIf(once, "Write it out here", "Accept")      ' 1.47.0 (M-AM5)
        Case "leave": SKW_FuAnswerWords = IIf(once, "Keep the acronym", "Deny")
        Case "fixed": SKW_FuAnswerWords = IIf(once, "Written out in Word", "Fixed in Word")
        Case Else: SKW_FuAnswerWords = "Not answered yet"
    End Select
    If Len(FuGet(x, "answer")) > 0 Then SKW_FuAnswerWords = SKW_FuAnswerWords & IIf(FuGet(x, "from") = "word", " (in Word)", " (in the app)")
End Function

' The change finding i makes, in words: each edit as "find" becomes "replace".
Public Function SKW_FuChange(ByVal i As Long) As String
    Dim e As Object, s As String
    If SKW_FuItem(i) Is Nothing Then Exit Function
    If FuGet(SKW_FuItem(i), "kind") = "once" And FuList(SKW_FuItem(i), "edits").Count = 0 Then   ' 1.41.0 (M-UO)
        SKW_FuChange = "Its one use is in a picture: write it out there, or keep the acronym.": Exit Function
    End If
    For Each e In FuList(SKW_FuItem(i), "edits")
        s = s & IIf(Len(s) > 0, vbCr, "") & """" & Left$(FuGet(e, "find"), 80) & """ becomes """ & Left$(FuGet(e, "replace"), 80) & """"
    Next
    SKW_FuChange = s
End Function

' Scrolls to finding i and selects it. "" when found, else why it is left.
Public Function SKW_FuShow(ByVal i As Long) As String
    Dim r As Object, why As String, edits As Collection
    If SKW_FuItem(i) Is Nothing Or mFuDoc Is Nothing Then Exit Function
    Set edits = FuList(SKW_FuItem(i), "edits")
    If edits.Count = 0 And FuGet(SKW_FuItem(i), "kind") = "once" Then Exit Function    ' 1.41.0: a picture's; its change says so
    If edits.Count = 0 Then SKW_FuShow = "Nothing to find for this one.": Exit Function
    On Error Resume Next
    Set r = FuLocate(mFuDoc, edits(1), why)
    If r Is Nothing Then
        If why = "already" Then SKW_FuShow = "Already done here." Else SKW_FuShow = "The text here changed since the app's check, so this one is left as it is."
        Exit Function
    End If
    If Not SKW_IsQuiet() Then
        r.Select
        mFuDoc.ActiveWindow.ScrollIntoView r, True
    End If
End Function

' Fix: makes finding i's change now, as tracked changes, and keeps Fixed in Word. Says what was done.
Public Function SKW_FuFix(ByVal i As Long) As String
    Dim x As Object, n As Long, done As Long, msg As String, once As Boolean
    Set x = SKW_FuItem(i)
    If x Is Nothing Then Exit Function
    once = FuWrites(x)
    If once And FuList(x, "edits").Count = 0 Then      ' 1.41.0 (M-UO): its one use is in a picture
        SKW_FuFix = "Its one use is in a picture: write it out there. Nothing was changed.": Exit Function
    End If
    msg = FuMake(x, FuList(x, "edits"), n, done)
    If Len(msg) > 0 Then SKW_FuFix = msg: Exit Function
    x("answer") = "fixed": x("from") = "word"
    FuRecord mFuFile, mFuVol, FuGet(x, "key"), "fixed"
    SKW_FuFix = IIf(once, "Written out: ", "Fixed: ") & n & " tracked change(s)" & IIf(done > 0, ", " & done & " already done", "") & "."
End Function

' Makes finding x's edits as tracked changes: n made, done already there. Returns "" or why nothing was made.
Private Function FuMake(ByVal x As Object, ByVal edits As Collection, ByRef n As Long, ByRef done As Long) As String
    Dim e As Object, r As Object, why As String, plan As New Collection, item As Variant, track As Boolean, msg As String, first As Boolean
    first = True
    For Each e In edits
        Set r = Nothing
        Set r = FuLocate(mFuDoc, e, why)
        If r Is Nothing Then
            If why = "already" Then
                done = done + 1
            ElseIf first And FuGet(x, "kind") = "before" Then
                FuMake = "Not fixed: the text where it is first used changed since the app's check. Fix it by hand, or check the draft again in the app."
                Exit Function
            End If
        Else
            plan.Add Array(r, FuGet(e, "find"), FuGet(e, "replace"))
        End If
        first = False
    Next
    If plan.Count = 0 And done = 0 Then FuMake = "Not changed: the text here changed since the app's check.": Exit Function
    If plan.Count = 0 Then Exit Function
    msg = SKW_Begin("First Use: " & FuGet(x, "term"), True)
    If Len(msg) > 0 Then FuMake = msg: Exit Function
    track = mFuDoc.TrackRevisions
    On Error GoTo Fail
    mFuDoc.TrackRevisions = True
    For Each item In plan
        FuApply mFuDoc, item(0), item(1), item(2)
        n = n + 1
    Next
    mFuDoc.TrackRevisions = track
    SKW_Finish
    Exit Function
Fail:
    msg = Err.Description
    On Error Resume Next
    mFuDoc.TrackRevisions = track
    SKW_Finish
    FuMake = "Stopped: " & msg
End Function

' Leave as it is: kept for the app too. 1.41.0 (M-UO): Keep the acronym on a Used once finding where the acronym stands
' alone (its write-out replaces the acronym) spells it out there, "Meaning (TERM)", as the app's copy does.
Public Function SKW_FuLeave(ByVal i As Long) As String
    Dim x As Object, e As Object, k As Object, kk As Variant, keep As New Collection, n As Long, done As Long, msg As String
    Dim es As Collection
    Set x = SKW_FuItem(i)
    If x Is Nothing Then Exit Function
    Set es = FuList(x, "edits")
    If FuGet(x, "kind") = "once" And es.Count > 0 Then
        Set e = es(1)
        If FuGet(e, "find") = FuGet(x, "term") Then
            Set k = CreateObject("Scripting.Dictionary")
            For Each kk In e.Keys
                If Not IsObject(e(kk)) Then k(kk) = e(kk)
            Next
            k("replace") = FuGet(e, "replace") & " (" & FuGet(x, "term") & ")"
            keep.Add k
            msg = FuMake(x, keep, n, done)
            If Len(msg) > 0 Then SKW_FuLeave = Replace(msg, "Not changed:", "Not spelled out:"): Exit Function
        End If
    End If
    x("answer") = "leave": x("from") = "word"
    If FuWrites(x) Then msg = "Acronym kept" & IIf(n + done > 0, ", spelled out here", "") & "." Else msg = "Left as it is."
    If FuRecord(mFuFile, mFuVol, FuGet(x, "key"), "leave") Then SKW_FuLeave = msg Else SKW_FuLeave = msg & " The answer could not be kept for the app."
End Function

' Make all accepted (was Fix all answered Fix; 1.47.0, M-AM5): the ones accepted (in the app or here), one tracked change each.
Public Function SKW_FuFixAll() As String
    Dim i As Long, n As Long, s As String, r As String
    For i = 1 To SKW_FuCount()
        If FuGet(SKW_FuItem(i), "answer") = "fix" Then
            r = SKW_FuFix(i)
            If Left$(r, 6) = "Fixed:" Or Left$(r, 12) = "Written out:" Then n = n + 1 Else s = s & vbCr & FuGet(SKW_FuItem(i), "term") & ": " & r
        End If
    Next
    SKW_FuFixAll = n & " accepted finding(s) made as tracked changes." & s
End Function

' Opens the First Use form beside the document (it stays open while you work in the document).
Public Sub FirstUse()
    Dim s As String
    s = SKW_FuOpen("")
    If Left$(s, 3) = "NO|" Then
        If SKW_IsQuiet() Then Exit Sub
        If MsgBox(Mid$(s, 4) & vbCr & vbCr & "Run Acronym Quick Check (text only) now?", vbYesNo + vbQuestion, SKW_APP) = vbYes Then AcronymQuickCheck
        Exit Sub
    End If
    frmSKWFirstUse.Show vbModeless
End Sub

' =====================================================================
' 1.37.0 (M-XS; app 4.201.0, XS-B, open item 169; the app's acronyms direction page, "A wrong use or a scan mistake,
' and excluding highlighted text in the app or in Word"; his cards XS4 "Both items, same words" and XS5 "Straight into
' the workbook", 2026-12-15). On selected text, the same two as the app's right-click:
'   Not a term here: a real term, not used as one here. This place only or This effort. Written to
'     <effort's folder>\Stationkeeper Data\not_here_word.json (this file only; the app's files are never written):
'     {"format": 1, "answers": [{"term", "where": "place" | "effort", "sentence", "document", "at"}]}
'     The app takes each answer in once, when Acronyms opens or after a scan. Never an exclusion list.
'   Add to exclusion list: the scan's mistake, never a term. A row on the Exclusion List tab of the effort's workbook
'     (<effort>_Effort_Record.xlsx), its Note "Added from Macro, <document>". 1.52.0 (MC1, open item 214; his words
'     2026-12-20 17:36 MT, "the macros fix and enforce but should not be the source of changes to the global lists of
'     any kind"): this effort only; the Every effort choice is gone (a shared list is changed in the app). If Excel has
'     the workbook open, nothing is written and Word says so.
' The ribbon's right-click (Stationkeeper Ribbon) calls SKW_XsNotHereMenu and SKW_XsExcludeMenu with the choice made.
' =====================================================================

' Says the selected words are a real term not used as one: in this place only, or in this whole effort. The Stationkeeper app takes it in when Acronyms next opens. Never puts them on an exclusion list.
Public Sub NotATermHere()
    Dim t As String, a As VbMsgBoxResult
    t = SKW_XsSelected()
    If Len(t) = 0 Then SKW_Say XS_NO_SEL: Exit Sub
    a = MsgBox("Not a term here: " & t & vbCr & vbCr & _
        "Yes: This place only. A real term, not used as one here; it stays a find everywhere else." & vbCr & _
        "No: This effort. Not used as a term anywhere in this effort." & vbCr & _
        "Cancel: nothing changes." & vbCr & vbCr & "It never goes on an exclusion list.", vbYesNoCancel + vbQuestion, SKW_APP)
    If a = vbYes Then SKW_Say SKW_XsNotHere(t, "place")
    If a = vbNo Then SKW_Say SKW_XsNotHere(t, "effort")
End Sub

' Puts the selected words on this effort's Exclusion List: the scan's mistake, never a term (an ordinary word, a misread). Writes the row straight into the effort's workbook, marked Added from Macro. No Global list is changed.
Public Sub AddToExclusionList()
    Dim t As String
    t = SKW_XsSelected()
    If Len(t) = 0 Then SKW_Say XS_NO_SEL: Exit Sub
    If MsgBox("Add to this effort's exclusion list: " & t & vbCr & vbCr & _
        "The Exclusion List tab of this effort's workbook, marked Added from Macro. The Stationkeeper app does not offer it again in this effort." & vbCr & vbCr & _
        "A shared list for every effort is changed in the Stationkeeper app.", vbOKCancel + vbQuestion, SKW_APP) = vbOK Then SKW_Say SKW_XsExclude(t, "effort")
End Sub

' The right-click's items (Stationkeeper Ribbon): where is "place" or "effort".
Public Sub SKW_XsNotHereMenu(ByVal where As String)
    Dim t As String
    t = SKW_XsSelected()
    If Len(t) = 0 Then SKW_Say XS_NO_SEL Else SKW_Say SKW_XsNotHere(t, where)
End Sub

' where: "effort" (1.52.0: an older ribbon's "every" is this effort too).
Public Sub SKW_XsExcludeMenu(ByVal where As String)
    Dim t As String
    t = SKW_XsSelected()
    If Len(t) = 0 Then SKW_Say XS_NO_SEL Else SKW_Say SKW_XsExclude(t, "effort")
End Sub

' The selected words as written, spaces tidied; "" with nothing selected.
Public Function SKW_XsSelected() As String
    Dim s As String
    On Error Resume Next
    If Documents.Count = 0 Then Exit Function
    If Selection.Type <> wdSelectionNormal Then Exit Function
    s = Selection.Range.Text
    SKW_XsSelected = XsTidy(s)
End Function

Private Function XsTidy(ByVal s As String) As String
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    re.Pattern = "[\s \u000B\u0007]+"
    XsTidy = Trim$(re.Replace(s, " "))
End Function

' The effort's Stationkeeper Data folder for d: the one in d's folder or up to eight folders above, else the
' linked effort's. "" when there is none.
Public Function SKW_XsDataDir(ByVal d As Object) As String
    Dim fso As Object, f As String, i As Long, info As Object
    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    f = d.Path
    If Len(f) > 0 And LCase$(Left$(f, 4)) <> "http" Then
        For i = 1 To 8
            If Len(f) = 0 Then Exit For
            If fso.FolderExists(f & XS_DATA) Then SKW_XsDataDir = f & XS_DATA: Exit Function
            f = fso.GetParentFolderName(f)
        Next
    End If
    Set info = Application.Run("SK_LinkInfo")
    If Not info Is Nothing Then
        If Len(info("dataDir")) > 0 Then
            If fso.FolderExists(info("dataDir")) Then SKW_XsDataDir = info("dataDir")
        End If
    End If
End Function

' Not a term here, from Word: one answer kept in not_here_word.json. Returns what to say.
Public Function SKW_XsNotHere(ByVal t As String, ByVal where As String) As String
    Dim dd As String, p As String, data As Object, lst As Object, s As String, a As Variant, first As Boolean, sent As String
    If Documents.Count = 0 Then SKW_XsNotHere = "Open a document first.": Exit Function
    If Len(t) = 0 Then SKW_XsNotHere = XS_NO_SEL: Exit Function
    dd = SKW_XsDataDir(ActiveDocument)
    If Len(dd) = 0 Then
        SKW_XsNotHere = "This document is not in a Stationkeeper effort's folder, and no effort is linked, so there is nowhere to keep the answer. Nothing was written."
        Exit Function
    End If
    On Error Resume Next
    sent = XsTidy(Selection.Range.Sentences(1).Text)
    p = dd & "\" & XS_FILE
    If Len(Dir$(p)) > 0 Then Set data = SKW_Json(SKW_ReadUtf8(p))
    On Error GoTo Fail
    s = "{""format"": 1, ""answers"": ["
    If Not data Is Nothing Then
        If TypeName(data("answers")) = "Collection" Then Set lst = data("answers")
    End If
    If Not lst Is Nothing Then
        For Each a In lst
            If IsObject(a) Then
                If TypeName(a) = "Dictionary" Then s = s & IIf(first, ", ", "") & XsAnswer(FuGet(a, "term"), FuGet(a, "where"), FuGet(a, "sentence"), FuGet(a, "document"), FuGet(a, "at")): first = True
            End If
        Next
    End If
    s = s & IIf(first, ", ", "") & XsAnswer(t, where, sent, ActiveDocument.Name, Format$(Now, "yyyy-mm-dd hh:nn:ss")) & "]}"
    SKW_WriteUtf8 p, s
    If where = "place" Then
        SKW_XsNotHere = t & ": not a term in this place. It stays a find everywhere else. The Stationkeeper app takes it in when Acronyms next opens."
    Else
        SKW_XsNotHere = t & ": Not a term in this effort. It is not on any exclusion list. The Stationkeeper app takes it in when Acronyms next opens."
    End If
    Exit Function
Fail:
    SKW_XsNotHere = "The answer could not be written to " & p & " (" & Err.Description & "). Nothing was changed."
End Function

Private Function XsAnswer(ByVal t As String, ByVal where As String, ByVal sent As String, ByVal doc As String, ByVal at As String) As String
    XsAnswer = "{""term"": " & FuQ(t) & ", ""where"": " & FuQ(where) & ", ""sentence"": " & FuQ(sent) & _
               ", ""document"": " & FuQ(doc) & ", ""at"": " & FuQ(at) & "}"
End Function

' The app's tab rule (exclusionlists.tab_for), with Word's own dictionary for "an ordinary English word": one word of
' letters that Word spells right in lower case goes to Terminology; anything else to Acronyms, Abbreviations, Units.
Public Function SKW_XsTab(ByVal t As String) As String
    Dim re As Object, ok As Boolean
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "^[A-Za-z]{2,}$"
    SKW_XsTab = "Acronyms, Abbreviations, Units"
    If Not re.Test(t) Then Exit Function
    On Error Resume Next
    ok = Application.CheckSpelling(LCase$(t))
    If ok Then SKW_XsTab = "Terminology"
End Function

' The effort's workbook (<effort>_Effort_Record.xlsx) beside its Stationkeeper Data folder; "" when there is none.
Public Function SKW_XsEffortBook(ByVal dd As String) As String
    Dim f As String, nm As String
    If Len(dd) = 0 Then Exit Function
    f = Left$(dd, InStrRev(dd, "\"))
    nm = Dir$(f & "*_Effort_Record.xlsx")
    If Len(nm) > 0 Then SKW_XsEffortBook = f & nm
End Function

' True when nothing (Excel) holds the file.
Private Function XsFree(ByVal p As String) As Boolean
    Dim f As Integer
    On Error GoTo Held
    f = FreeFile
    Open p For Binary Access Read Write Lock Read Write As #f
    Close #f
    XsFree = True
    Exit Function
Held:
End Function

' Add to exclusion list, from Word: this effort's Exclusion List only (1.52.0; where is kept for older callers). The row goes
' straight into the effort's workbook, its Note "Added from Macro, <document>". Returns what to say.
Public Function SKW_XsExclude(ByVal t As String, ByVal where As String) As String
    Dim p As String, tabName As String, rows As Collection, row As Object, added As Long, changed As Long, same As Long, why As String
    If Documents.Count = 0 Then SKW_XsExclude = "Open a document first.": Exit Function
    If Len(t) = 0 Then SKW_XsExclude = XS_NO_SEL: Exit Function
    tabName = SKW_XsTab(t)
    p = SKW_XsEffortBook(SKW_XsDataDir(ActiveDocument))
    If Len(p) = 0 Then
        SKW_XsExclude = "This document's effort has no workbook yet, so it has no Exclusion List of its own. Open the effort in the Stationkeeper app first. Nothing was written."
        Exit Function
    End If
    If Not XsFree(p) Then
        SKW_XsExclude = "The effort's workbook is open in Excel, so nothing was written to it. Close it there and try again."
        Exit Function
    End If
    Set row = CreateObject("Scripting.Dictionary")
    row("Term") = t
    row("List") = tabName
    row("Note") = "Added from Macro, " & ActiveDocument.Name
    row("Added") = Format$(Date, "yyyy-mm-dd")
    Set rows = New Collection
    rows.Add row
    why = SKW_BookWriteTo(p, "Exclusion List", "Term", rows, False, added, changed, same)
    If Len(why) > 0 Then
        If InStr(why, "has no Exclusion List sheet") > 0 Then
            why = "The effort's workbook has no Exclusion List tab yet. Add one term from the Stationkeeper app first (Not a term..., Add to exclusion list, This effort). Nothing was written."
        End If
        SKW_XsExclude = why
    ElseIf added > 0 Then
        SKW_XsExclude = t & ": on this effort's Exclusion List (" & tabName & "), marked Added from Macro. The Stationkeeper app does not offer it again in this effort."
    Else
        SKW_XsExclude = t & " is already on this effort's Exclusion List. Nothing was added."
    End If
End Function

' =====================================================================
' 1.46.0 (M-TF of claude/stationkeeper-acronyms-direction.md, "Correcting a term's letters..."; his card of 2026-12-17,
' "Yes, a comment on each"; with Stationkeeper 4.249.0). The effort's Wall of Truth says how a term is written (PoP) and
' the forms never to write (POP). The app publishes them for the linked effort (rules.json, right_forms; read here as
' the "Right forms" list). Mark Wrong Forms puts a comment on each place the draft writes a Never write form, naming the
' right form and why: "Write PoP: incorrect letter case." when only the capitals differ (matched as written, so PoP itself
' is never marked), else "Write PoP: misspelling." (matched in any capitals). Whole words only. The body text only.
' A place already carrying that comment is not marked again. Changes no text; one Ctrl+Z takes the comments off.
' =====================================================================

' Puts a comment on each place this draft writes a form the effort's Wall of Truth says never to write (POP where the wall says PoP), naming the right form and why. Changes no text. One Ctrl+Z takes the comments off.
Public Sub MarkWrongForms()
    SKW_Say SKW_MarkWrongForms()
End Sub

' True when a Never write form differs from the right form only by its capitals (POP for PoP).
Public Function SKW_TfCaseOnly(ByVal w As String, ByVal rf As String) As Boolean
    If Len(w) = 0 Then Exit Function
    SKW_TfCaseOnly = (StrComp(w, rf, vbBinaryCompare) <> 0 And StrComp(w, rf, vbTextCompare) = 0)
End Function

' The comment for a wrong form.
Public Function SKW_TfNote(ByVal w As String, ByVal rf As String) As String
    SKW_TfNote = "Write " & rf & ": " & IIf(SKW_TfCaseOnly(w, rf), "incorrect letter case.", "misspelling.")
End Function

Private Function TfWordChar(ByVal c As String) As Boolean
    If Len(c) = 0 Then Exit Function
    TfWordChar = (c Like "[A-Za-z0-9_]") Or AscW(c) > 191
End Function

' The places in d's body that write a Never write form: each a Dictionary (start, end, wrong, right, note), in reading
' order. n returns how many right forms were read.
Public Function SKW_TfPlaces(ByVal d As Object, Optional ByRef n As Long) As Collection
    Dim out As New Collection, r As Object, rf As String, w As Variant, ww As String, rg As Object, x As Object, taken As Object
    Dim i As Long, k As Long, done As Boolean, cb As String, ca As String
    Set taken = CreateObject("Scripting.Dictionary")
    n = 0
    For Each r In SKW_Rows("Right forms")
        rf = ""
        If r.Exists("write") Then rf = Trim$(r("write"))
        If Len(rf) > 0 And r.Exists("never") Then
            n = n + 1
            For Each w In Split(r("never"), ",")
                ww = Trim$(CStr(w))
                If Len(ww) > 0 And Len(ww) < 250 And StrComp(ww, rf, vbBinaryCompare) <> 0 Then
                    Set rg = d.Content.Duplicate
                    With rg.Find
                        .ClearFormatting
                        .Text = SKW_FuFindText(ww)      ' 1.53.0: ^ is Find's code mark, so in^3 is looked for as in^^3
                        .MatchCase = SKW_TfCaseOnly(ww, rf)
                        .MatchWholeWord = False
                        .MatchWildcards = False
                        .Forward = True
                        .Wrap = 0
                    End With
                    Do While rg.Find.Execute
                        If rg.End <= rg.Start Then Exit Do
                        cb = "": ca = ""
                        If rg.Start > 0 Then cb = d.Range(rg.Start - 1, rg.Start).Text
                        If rg.End < d.Content.End Then ca = d.Range(rg.End, rg.End + 1).Text
                        If Not TfWordChar(cb) And Not TfWordChar(ca) And Not taken.Exists(CStr(rg.Start)) Then
                            taken(CStr(rg.Start)) = True
                            Set x = CreateObject("Scripting.Dictionary")
                            x("start") = rg.Start: x("end") = rg.End: x("wrong") = rg.Text: x("right") = rf
                            x("note") = SKW_TfNote(ww, rf)
                            ' in reading order
                            done = False
                            For i = 1 To out.Count
                                If out(i)("start") > x("start") Then out.Add x, Before:=i: done = True: Exit For
                            Next
                            If Not done Then out.Add x
                        End If
                        rg.Collapse 0
                        k = k + 1
                        If k > 5000 Then Exit Do
                    Loop
                End If
            Next
        End If
    Next
    Set SKW_TfPlaces = out
End Function

Public Function SKW_MarkWrongForms() As String
    Dim d As Object, places As Collection, x As Object, c As Object, have As Object, n As Long, marked As Long, again As Long
    Dim msg As String, counts As Object, k As Variant, lst As String, i As Long
    If Documents.Count = 0 Then SKW_MarkWrongForms = "Open a document first.": Exit Function
    If Not SKW_FromEffort("Right forms") Then
        If SKW_Effort()("ok") Then
            SKW_MarkWrongForms = "The linked effort's data has no right forms yet. Open the effort in Stationkeeper 4.249.0 or later so it publishes them, then run this again."
        Else
            SKW_MarkWrongForms = TF_NONE
        End If
        Exit Function
    End If
    Set d = ActiveDocument
    Application.ScreenUpdating = False
    Set places = SKW_TfPlaces(d, n)
    Application.ScreenUpdating = True
    If n = 0 Then
        SKW_MarkWrongForms = "The effort's Wall of Truth has no Never write forms yet, so there is nothing to mark. Add one in the Stationkeeper app (Wrong form of... on an acronym card, or the Wall of Truth page)."
        Exit Function
    End If
    If places.Count = 0 Then
        SKW_MarkWrongForms = "No wrong forms in this document's text. Checked " & n & " right form(s) from the effort's Wall of Truth."
        Exit Function
    End If
    Set have = CreateObject("Scripting.Dictionary")
    For Each c In d.Comments
        have(c.Scope.Start & "|" & c.Scope.End & "|" & c.Range.Text) = True
    Next
    msg = SKW_Begin("Mark wrong forms", True)
    If Len(msg) > 0 Then SKW_MarkWrongForms = msg: Exit Function
    Set counts = CreateObject("Scripting.Dictionary")
    For Each x In places                                  ' counted in reading order
        If have.Exists(x("start") & "|" & x("end") & "|" & x("note")) Then
            again = again + 1
            x("skip") = True
        Else
            counts(x("wrong")) = counts(x("wrong")) + 1
        End If
    Next
    On Error GoTo Fail
    ' Added from the last place to the first: each comment puts a mark in the text, which moves every place after it.
    For i = places.Count To 1 Step -1
        Set x = places(i)
        If Not x.Exists("skip") Then
            d.Comments.Add d.Range(x("start"), x("end")), x("note")
            marked = marked + 1
        End If
    Next
    SKW_Finish
    For Each k In counts.Keys
        lst = lst & IIf(Len(lst) > 0, ", ", "") & k & " (" & counts(k) & ")"
    Next
    If marked = 0 Then
        SKW_MarkWrongForms = "Every wrong form here already has its comment (" & again & "). Nothing was added."
    Else
        SKW_MarkWrongForms = "Marked " & marked & " place(s) with a comment: " & lst & "." & _
            IIf(again > 0, " " & again & " already had one.", "") & " The text was not changed. One Ctrl+Z takes the comments off."
    End If
    Exit Function
Fail:
    msg = Err.Description
    On Error Resume Next
    SKW_Finish
    SKW_MarkWrongForms = "Stopped: " & msg & ". Press Ctrl+Z to undo what was done."
End Function

' =====================================================================
' 1.57.0 (M-OP of claude/stationkeeper-where-things-stand-direction.md, "Choices made on purpose"; his pick 2026-12-22
' 16:08 MT, "Warn before, catch after"; with Stationkeeper 4.315.0). A choice marked On Purpose on the app's First use is
' written to on_purpose.json beside first_use_fixes.json:
'   {"format": 1, "volumes": {"<volume>": {"draft", "checked", "undone", "choices": [{"term", "para", "context", "at", "find", "comment"}]}}}
' Show Choices on Purpose puts each one's comment on its words, by Stationkeeper, for the person editing. Run again, its
' own comments from before are replaced, so none is there twice. Take Out Stationkeeper's Comments takes out every comment
' by Stationkeeper (these, and the setup's references for authors). One with a reply stays: the reply is a person's.
' No text is changed. One Ctrl+Z puts either back.
' =====================================================================

' Puts a comment on each place this volume writes a term its way on purpose, as marked in the Stationkeeper app (First use, On Purpose), so the person editing knows to keep it. Changes no text. One Ctrl+Z takes the comments off.
Public Sub ShowChoicesOnPurpose()
    Dim r As String, vols As Variant, i As Long, s As String, pick As String
    r = SKW_ShowChoicesOnPurpose("")
    If Left$(r, 5) = "VOLS|" Then
        vols = Split(Mid$(r, 6), vbTab)
        For i = 0 To UBound(vols)
            s = s & (i + 1) & "  " & vols(i) & vbCr
        Next
        pick = InputBox("Which volume is this document?" & vbCr & vbCr & s & vbCr & "Type the number.", "Show Choices on Purpose")
        If Not IsNumeric(pick) Then Exit Sub
        If CLng(pick) < 1 Or CLng(pick) > UBound(vols) + 1 Then Exit Sub
        r = SKW_ShowChoicesOnPurpose(CStr(vols(CLng(pick) - 1)))
    End If
    SKW_Say r
End Sub

' Takes every comment Stationkeeper wrote out of this document: the choices made on purpose, and the setup's references for authors. Comments by people stay. One Ctrl+Z puts them back.
Public Sub TakeOutStationkeeperComments()
    SKW_Say SKW_TakeOutComments()
End Sub

' True for a comment Stationkeeper wrote: by its name on it. Word can change the name (Remove personal information on save
' does), so a choice's comment is also known by the whole of the app's wording. A person's own that only starts like one stays.
Private Function OpOurs(ByVal c As Object, ByVal choicesOnly As Boolean) As Boolean
    Dim t As String
    t = c.Range.Text
    If c.Author = "Stationkeeper" And c.Initial = "SK" Then
        OpOurs = (Not choicesOnly) Or Left$(t, 12) = "On purpose: "
    Else
        OpOurs = OpWording(t)
    End If
End Function

' The app's own wording (onpurpose.words): On purpose: <term> is ... here. <reason> Please keep it this way. (<who, day>)
Private Function OpWording(ByVal t As String) As Boolean
    Dim p As Long, tail As String
    If Left$(t, 12) <> "On purpose: " Then Exit Function
    If InStr(1, t, " is spelled out here.", vbBinaryCompare) = 0 And InStr(1, t, " is left as the acronym here.", vbBinaryCompare) = 0 And _
        InStr(1, t, " is written in words here, without the acronym.", vbBinaryCompare) = 0 Then Exit Function
    p = InStrRev(t, " Please keep it this way.", -1, vbBinaryCompare)
    If p = 0 Then Exit Function
    tail = Mid$(t, p + Len(" Please keep it this way."))
    OpWording = (Len(tail) = 0 Or (Left$(tail, 2) = " (" And Right$(tail, 1) = ")"))
End Function

Private Function OpReplies(ByVal c As Object) As Long
    On Error Resume Next                    ' Word 2010 has no replies
    OpReplies = c.Replies.Count
End Function

' Takes ours out, last one first. held: how many have a reply, so stay.
Private Function OpTakeOut(ByVal d As Object, ByVal choicesOnly As Boolean, ByRef held As Long) As Long
    Dim i As Long
    For i = d.Comments.Count To 1 Step -1
        If i <= d.Comments.Count Then
            If OpOurs(d.Comments(i), choicesOnly) Then
                If OpReplies(d.Comments(i)) > 0 Then
                    held = held + 1
                Else
                    d.Comments(i).Delete
                    OpTakeOut = OpTakeOut + 1
                End If
            End If
        End If
    Next
End Function

Public Function SKW_TakeOutComments() As String
    Dim d As Object, c As Object, n As Long, held As Long, msg As String
    If Documents.Count = 0 Then SKW_TakeOutComments = "Open a document first.": Exit Function
    Set d = ActiveDocument
    For Each c In d.Comments
        If OpOurs(c, False) Then n = n + 1
    Next
    If n = 0 Then SKW_TakeOutComments = "No comments by Stationkeeper in this document.": Exit Function
    msg = SKW_Begin("Take out Stationkeeper's comments", True)
    If Len(msg) > 0 Then SKW_TakeOutComments = msg: Exit Function
    On Error GoTo Fail
    n = OpTakeOut(d, False, held)
    SKW_Finish
    SKW_TakeOutComments = "Took out " & n & " comment(s) by Stationkeeper. " & d.Comments.Count & " other comment(s) are still here." & _
        IIf(held > 0, " " & held & " of them are by Stationkeeper with a reply: read the reply, then delete them yourself.", "") & _
        " The text was not changed. One Ctrl+Z puts them back."
    Exit Function
Fail:
    msg = Err.Description
    On Error Resume Next
    SKW_Finish
    SKW_TakeOutComments = "Stopped: " & msg & ". Press Ctrl+Z to undo what was done."
End Function

' Whether a comment with these words is on this place already. Its place gone (r Nothing): the one there is it.
Private Function OpThere(ByVal d As Object, ByVal words As String, ByVal r As Object) As Boolean
    Dim c As Object
    If r Is Nothing Then OpThere = True: Exit Function
    For Each c In d.Comments
        If c.Range.Text = words Then
            If c.Scope.Start <= r.End And c.Scope.End >= r.Start Then OpThere = True: Exit Function
        End If
    Next
End Function

' volume "" finds it by the document's name. Returns what was done, "NO|why", or "VOLS|" & the volumes (vbTab between).
Public Function SKW_ShowChoicesOnPurpose(ByVal volume As String) As String
    Dim d As Object, p As String, data As Object, vols As Object, vk As Variant, vname As String, names As String, msg As String
    Dim ch As Object, r As Object, why As String, c As Object, k As Object, have As Object, n As Long, held As Long, gone As Long
    Dim list As Collection
    If Documents.Count = 0 Then SKW_ShowChoicesOnPurpose = "Open a document first.": Exit Function
    Set d = ActiveDocument
    p = FuDataFile(d, "on_purpose.json")
    If Len(p) = 0 Then
        SKW_ShowChoicesOnPurpose = "Nothing is marked on purpose for this document's effort. In the Stationkeeper app (4.315.0 or later), open " & _
            "Acronyms > First use, pick the volume, and choose On Purpose on a finding or Mark a Term."
        Exit Function
    End If
    On Error GoTo Unreadable
    Set data = SKW_Json(SKW_ReadUtf8(p))
    If data Is Nothing Then GoTo Unreadable
    If FuGet(data, "format") <> "1" Then GoTo Unreadable
    Set vols = data("volumes")
    On Error GoTo 0
    If Len(volume) > 0 Then
        If vols.Exists(volume) Then vname = volume
    Else
        For Each vk In vols.Keys
            If LCase$(FuGet(vols(vk), "draft")) = LCase$(d.Name) Then vname = vk: Exit For
        Next
        If Len(vname) = 0 And vols.Count = 1 Then vname = vols.Keys()(0)
    End If
    If Len(vname) = 0 Then
        For Each vk In vols.Keys
            names = names & IIf(Len(names) > 0, vbTab, "") & vk
        Next
        SKW_ShowChoicesOnPurpose = "VOLS|" & names
        Exit Function
    End If
    Set list = FuList(vols(vname), "choices")
    If list.Count = 0 Then
        SKW_ShowChoicesOnPurpose = "Nothing is kept on purpose in " & vname & " (read in the Stationkeeper app " & FuGet(vols(vname), "checked") & ")."
        Exit Function
    End If
    msg = SKW_Begin("Show choices on purpose", True)
    If Len(msg) > 0 Then SKW_ShowChoicesOnPurpose = msg: Exit Function
    On Error GoTo Fail
    OpTakeOut d, True, held                             ' its own from before, so none is there twice
    Set have = CreateObject("Scripting.Dictionary")
    For Each c In d.Comments                            ' one with a reply stayed: not added again
        have(c.Range.Text) = True
    Next
    For Each ch In list
        Set r = Nothing
        If have.Exists(FuGet(ch, "comment")) Then Set r = FuLocate(d, ch, why)     ' 1.74.0: the same words can stand at another choice
        If have.Exists(FuGet(ch, "comment")) And OpThere(d, FuGet(ch, "comment"), r) Then
            n = n + 1
        Else
            If r Is Nothing Then Set r = FuLocate(d, ch, why)
            If r Is Nothing Then
                gone = gone + 1
            Else
                Set k = d.Comments.Add(r, FuGet(ch, "comment"))
                On Error Resume Next                    ' a Word that keeps the person's name on it: known by its words
                k.Author = "Stationkeeper": k.Initial = "SK"
                On Error GoTo Fail
                n = n + 1
            End If
        End If
    Next
    SKW_Finish
    SKW_ShowChoicesOnPurpose = n & " choice(s) made on purpose in " & vname & " have a comment." & _
        IIf(gone > 0, " " & gone & " could not be found here: the words changed since the app read " & FuGet(vols(vname), "draft") & ". Read this draft on First use in the app to see them.", "") & _
        " The text was not changed. Run Take Out Stationkeeper's Comments before the volume goes out. One Ctrl+Z takes the comments off."
    Exit Function
Unreadable:
    SKW_ShowChoicesOnPurpose = "The choices file cannot be read (" & p & "). Open Acronyms > First use in the Stationkeeper app again to write it."
    Exit Function
Fail:
    msg = Err.Description
    On Error Resume Next
    SKW_Finish
    SKW_ShowChoicesOnPurpose = "Stopped: " & msg & ". Press Ctrl+Z to undo what was done."
End Function
