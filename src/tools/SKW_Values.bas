Attribute VB_Name = "SKW_Values"
' =====================================================================
' Stationkeeper Tools: the value box (1.60.0, WM-1 of "His own macros, sorted" on
' claude/stationkeeper-technical-editing-direction.md). His card of 2026-12-23 21:18 MT: "Fill it in, let me change it".
' A tool that needs a font, a size, a line spacing or a margin asks here first. The answer is the effort's value when the
' effort sets one, else the Global Standards' value, and it says which. With none set the box is empty and the person
' picks. What the person picks instead is for this document only: no list, rule or value is ever written from here.
' Every tool that asks for such a value uses these functions, so a value reads and is told the same way in all of them.
' =====================================================================
Option Explicit

Public Const SKW_BODY As String = "*body"        ' in place of a style's name: the body text's value
Public Const SKW_TABLE As String = "*table"      ' the text in tables

Private Function F(ByVal r As Object, ByVal k As String) As String
    If r.Exists(k) Then F = Trim$(CStr(r(k)))
End Function

' Only Approved rows are used in documents; a blank Status counts as Approved (1.76.0: a Draft or Retired row gave its value).
Private Function InUse(ByVal r As Object) As Boolean
    Dim s As String
    s = LCase$(F(r, "status"))
    InUse = (Len(s) = 0 Or s = "approved")
End Function

' A number as it is written in a box: always with a period, whatever the PC's settings.
Public Function SKW_ValNum(ByVal v As Double) As String
    Dim s As String
    s = Trim$(Str$(Round(v, 2)))
    If Left$(s, 1) = "." Then s = "0" & s
    If Left$(s, 2) = "-." Then s = "-0" & Mid$(s, 2)
    SKW_ValNum = s
End Function

' Reads a typed number ("11", "11.5", "11,5", "11 pt", "1 in"). False when it is not one.
Public Function SKW_ValRead(ByVal t As String, ByRef v As Double) As Boolean
    Dim i As Long, c As String, dots As Long, digits As Long
    t = LCase$(Trim$(t))
    If Right$(t, 2) = "pt" Or Right$(t, 2) = "in" Then t = Trim$(Left$(t, Len(t) - 2))
    t = Replace(t, ",", ".")
    For i = 1 To Len(t)
        c = Mid$(t, i, 1)
        If c = "." Then
            dots = dots + 1
        ElseIf c >= "0" And c <= "9" Then
            digits = digits + 1
        Else
            Exit Function
        End If
    Next
    If digits = 0 Or dots > 1 Then Exit Function
    v = Val(t)
    SKW_ValRead = True
End Function

' ---------------------------------------------------------------------
' Line spacing, in words: Single, 1.15, 1.5, Double, Exactly 12 pt, At least 12 pt
' ---------------------------------------------------------------------
Public Function SKW_LinesSay(ByVal rule As Long, ByVal amount As Double) As String
    Select Case rule
        Case wdLineSpaceSingle: SKW_LinesSay = "Single"
        Case wdLineSpace1pt5: SKW_LinesSay = "1.5"
        Case wdLineSpaceDouble: SKW_LinesSay = "Double"
        Case wdLineSpaceExactly: SKW_LinesSay = "Exactly " & SKW_ValNum(amount) & " pt"
        Case wdLineSpaceAtLeast: SKW_LinesSay = "At least " & SKW_ValNum(amount) & " pt"
        Case wdLineSpaceMultiple
            If Abs(amount - 12) < 0.03 Then
                SKW_LinesSay = "Single"
            ElseIf Abs(amount - 24) < 0.03 Then
                SKW_LinesSay = "Double"
            Else
                SKW_LinesSay = SKW_ValNum(amount / 12)
            End If
        Case Else: SKW_LinesSay = ""                 ' more than one spacing there
    End Select
End Function

Public Function SKW_LinesOf(ByVal pf As Object) As String
    SKW_LinesOf = SKW_LinesSay(pf.LineSpacingRule, pf.LineSpacing)
End Function

' Reads a line spacing in words into Word's rule and amount. False when it is not one.
Public Function SKW_LinesRead(ByVal t As String, ByRef rule As Long, ByRef amount As Double) As Boolean
    Dim v As Double
    t = LCase$(Trim$(t))
    If t = "single" Then t = "1"
    If t = "double" Then t = "2"
    If Right$(t, 6) = " lines" Then t = Left$(t, Len(t) - 6)
    If Left$(t, 7) = "exactly" Then
        If Not SKW_ValRead(Mid$(t, 8), v) Then Exit Function
        If v < 1 Or v > 200 Then Exit Function
        rule = wdLineSpaceExactly: amount = v
    ElseIf Left$(t, 8) = "at least" Then
        If Not SKW_ValRead(Mid$(t, 9), v) Then Exit Function
        If v < 1 Or v > 200 Then Exit Function
        rule = wdLineSpaceAtLeast: amount = v
    Else
        If Right$(t, 2) = "pt" Or Right$(t, 2) = "in" Then Exit Function
        If Not SKW_ValRead(t, v) Then Exit Function
        If v < 0.5 Or v > 10 Then Exit Function      ' lines, not points
        amount = v * 12
        If Abs(v - 1) < 0.003 Then
            rule = wdLineSpaceSingle
        ElseIf Abs(v - 1.5) < 0.003 Then
            rule = wdLineSpace1pt5
        ElseIf Abs(v - 2) < 0.003 Then
            rule = wdLineSpaceDouble
        Else
            rule = wdLineSpaceMultiple
        End If
    End If
    SKW_LinesRead = True
End Function

Public Sub SKW_LinesSet(ByVal pf As Object, ByVal rule As Long, ByVal amount As Double)
    pf.LineSpacingRule = rule
    If rule = wdLineSpaceExactly Or rule = wdLineSpaceAtLeast Or rule = wdLineSpaceMultiple Then pf.LineSpacing = amount
End Sub

' ---------------------------------------------------------------------
' The value to fill in
' ---------------------------------------------------------------------
' A row of the Settings tab, or Nothing.
Private Function SettingRow(ByVal key As String) As Object
    Dim r As Object, nm As String
    For Each r In SKW_Rows("Settings")
        nm = F(r, "setting")
        If Len(nm) = 0 Then nm = F(r, "name")
        If StrComp(nm, key, vbTextCompare) = 0 Then
            If Len(F(r, "value")) > 0 Then Set SettingRow = r
            Exit Function
        End If
    Next
End Function

Private Function FromSetting(ByVal key As String) As String
    Dim r As Object
    Set r = SettingRow(key)
    If Not r Is Nothing Then FromSetting = F(r, "value") & "|" & IIf(F(r, "from") = "effort", "effort", "global")
End Function

' One cell of a row, with whose it is. A cell that points at a setting ("=body_size") gives that setting's value.
Private Function FromCell(ByVal r As Object, ByVal col As String, ByVal tabName As String) As String
    Dim v As String, own As Boolean
    v = F(r, col)
    If Len(v) = 0 Then Exit Function
    If Left$(v, 1) = "=" Then FromCell = FromSetting(Mid$(v, 2)): Exit Function
    If SKW_FromEffort(tabName) Then
        own = True
    ElseIf F(r, "from") = "effort" Then
        ' A row the effort laid over a Global one names its own cells; a row only the effort has is all its own.
        If r.Exists("*own") Then own = InStr(r("*own"), "|" & col & "|") > 0 Else own = True
    End If
    FromCell = v & "|" & IIf(own, "effort", "global")
End Function

Private Function LinesCell(ByVal r As Object) As String
    Dim v As String, a As Variant, k As Double, rule As String
    v = FromCell(r, "line spacing (lines, or pt if exact)", "Styles")
    If Len(v) = 0 Then v = FromCell(r, "line", "Styles")
    If Len(v) = 0 Then Exit Function
    a = Split(v, "|")
    rule = LCase$(Replace(F(r, "line rule"), " ", ""))
    If Not SKW_ValRead(a(0), k) Then
        LinesCell = LinesWord(a(0)) & "|" & a(1)
    ElseIf rule = "exactly" Or rule = "exact" Then
        LinesCell = "Exactly " & SKW_ValNum(k) & " pt|" & a(1)
    ElseIf rule = "atleast" Then
        LinesCell = "At least " & SKW_ValNum(k) & " pt|" & a(1)
    Else
        LinesCell = LinesWord(a(0)) & "|" & a(1)
    End If
    If Left$(LinesCell, 1) = "|" Then LinesCell = ""
End Function

' A line spacing as the app writes it, in the words used here; "" when it is not one.
Private Function LinesWord(ByVal v As String) As String
    Dim rule As Long, amount As Double
    If SKW_LinesRead(v, rule, amount) Then LinesWord = SKW_LinesSay(rule, amount)
End Function

' what: "font", "size" or "lines" for a style's name, SKW_BODY or SKW_TABLE; or "margin top", "margin bottom",
' "margin left", "margin right", "header distance", "footer distance" (no style).
' Returns "value|effort", "value|global", or "" when neither sets it.
Public Function SKW_ValFor(ByVal what As String, Optional ByVal styleName As String = SKW_BODY) As String
    Dim r As Object, v As String, a As Variant, k As Double, tail As String
    Select Case what
        Case "font", "size", "lines"
            If styleName <> SKW_BODY And styleName <> SKW_TABLE Then
                If Documents.Count > 0 Then Set r = SKW_StyleRowFor(SKW_Rows("Styles"), styleName, SKW_StyleSetInUse(ActiveDocument))
                If Not r Is Nothing Then
                    If Not InUse(r) Then Set r = Nothing
                End If
                If Not r Is Nothing Then
                    Select Case what
                        Case "font": v = FromCell(r, "font", "Styles")
                        Case "size"
                            v = FromCell(r, "size (pt)", "Styles")
                            If Len(v) = 0 Then v = FromCell(r, "size", "Styles")
                        Case "lines": v = LinesCell(r)
                    End Select
                End If
            Else
                tail = IIf(styleName = SKW_TABLE, "table", "body")
                If what = "lines" Then
                    If tail = "body" Then
                        v = FromSetting("line_spacing")
                        If Len(v) > 0 Then
                            a = Split(v, "|")
                            v = LinesWord(a(0))
                            If Len(v) > 0 Then v = v & "|" & a(1)
                        End If
                    End If
                Else
                    v = FromSetting(tail & "_" & what)
                End If
            End If
        Case "margin top", "margin bottom", "margin left", "margin right"
            v = FromSetting(Replace(what, " ", "_"))
            If Len(v) = 0 Then v = PageCell(Mid$(what, 8) & " margin (in)")
            If Len(v) = 0 Then v = PageCell(Mid$(what, 8))
        Case "header distance", "footer distance"
            v = PageCell(what & " (in)")
            If Len(v) = 0 Then v = PageCell(Left$(what, 6))
    End Select
    If Len(v) = 0 Then Exit Function
    a = Split(v, "|")
    If what <> "font" And what <> "lines" Then
        If Not SKW_ValRead(a(0), k) Then Exit Function
        v = SKW_ValNum(k) & "|" & a(1)
    End If
    SKW_ValFor = v
End Function

' The first portrait row of the Page setups tab that fills the column.
Private Function PageCell(ByVal col As String) As String
    Dim r As Object
    For Each r In SKW_Rows("Page setups")
        If InUse(r) And LCase$(Left$(F(r, "orientation"), 4)) <> "land" Then
            PageCell = FromCell(r, col, "Page setups")
            If Len(PageCell) > 0 Then Exit Function
        End If
    Next
End Function

' The line beside a box: whose value is in it. filled: SKW_ValFor's answer. now: what the box holds.
Public Function SKW_ValSay(ByVal filled As String, ByVal held As String) As String
    Dim a As Variant, who As String
    If Len(filled) = 0 Then
        SKW_ValSay = IIf(Len(Trim$(held)) = 0, "Not set: pick one", "This document only")
        Exit Function
    End If
    a = Split(filled, "|")
    If Len(Trim$(held)) = 0 Then
        SKW_ValSay = "Type a value (" & IIf(a(1) = "effort", "the effort", "Global") & ": " & a(0) & ")"
    ElseIf StrComp(Trim$(held), a(0), vbTextCompare) = 0 Then
        SKW_ValSay = IIf(a(1) = "effort", "The effort's value", "The Global value")
    Else
        who = IIf(a(1) = "effort", "the effort", "Global")
        SKW_ValSay = "This document only (" & who & ": " & a(0) & ")"
    End If
End Function

' The least the RFP allows for "body size", "table size", "body lines", "margin top" and the like, or 0 when it does not say.
Public Function SKW_ValLeast(ByVal item As String) As Double
    Dim r As Object
    For Each r In SKW_Rows("Page fit")
        If LCase$(F(r, "item")) = item Then SKW_ValLeast = Val(F(r, "least")): Exit Function
    Next
End Function

' A document can be on another template on purpose (his words 2026-12-23 22:17 MT: "I want to be sure that the card above
' doesn't bulldoze a doc with a different temaplte that may have been deliberately attached"). What to say when the
' document's template is not one on the Templates list; "" when it is, or when there is no such list.
Public Function SKW_ValOtherTemplate(ByVal d As Object) As String
    Dim r As Object, tpl As String, n As Long, st As String
    On Error Resume Next
    If Len(SKW_TestTemplate) > 0 Then tpl = SKW_TestTemplate Else tpl = d.AttachedTemplate.Name
    On Error GoTo 0
    If InStrRev(tpl, ".") > 1 Then tpl = Left$(tpl, InStrRev(tpl, ".") - 1)
    If Len(tpl) = 0 Then Exit Function
    For Each r In SKW_Rows("Templates")
        st = LCase$(F(r, "status"))
        If Len(F(r, "name")) > 0 And (st = "" Or st = "approved") Then
            n = n + 1
            If StrComp(F(r, "name"), tpl, vbTextCompare) = 0 Then Exit Function
        End If
    Next
    If n > 0 Then SKW_ValOtherTemplate = "This document is on another template, " & tpl & ". Check that these values belong in it. "
End Function

' The names on the Fonts allowed list, as the app's workbook (Fonts allowed: Name) and the tools' older one (Fonts: Font,
' Allowed) hold them. None when there is no such list.
Public Function SKW_ValAllowed() As Collection
    Dim c As New Collection, r As Object
    For Each r In SKW_Rows("Fonts allowed")
        If Len(F(r, "name")) > 0 And LCase$(F(r, "status")) <> "retired" And LCase$(F(r, "status")) <> "draft" Then c.Add F(r, "name")
    Next
    For Each r In SKW_Rows("Fonts")
        If Len(F(r, "font")) > 0 And (Len(F(r, "allowed")) = 0 Or SKW_IsYes(F(r, "allowed"))) Then c.Add F(r, "font")
    Next
    Set SKW_ValAllowed = c
End Function

' The fonts to offer: the ones on the Fonts allowed list first, then every other font on this PC, A to Z.
Public Function SKW_ValFonts() As Collection
    Dim c As New Collection, nm As Variant, seen As Object, a() As String, n As Long, i As Long, j As Long, t As String
    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = vbTextCompare
    For Each nm In SKW_ValAllowed()
        If Not seen.Exists(CStr(nm)) Then seen(CStr(nm)) = 1: c.Add CStr(nm)
    Next
    On Error GoTo Done
    ReDim a(1 To Application.FontNames.Count + 1)
    For Each nm In Application.FontNames
        If Not seen.Exists(CStr(nm)) And Left$(nm, 1) <> "@" Then seen(CStr(nm)) = 1: n = n + 1: a(n) = nm
    Next
    For i = 2 To n
        t = a(i)
        j = i - 1
        Do While j >= 1
            If StrComp(a(j), t, vbTextCompare) <= 0 Then Exit Do
            a(j + 1) = a(j)
            j = j - 1
        Loop
        a(j + 1) = t
    Next
    For i = 1 To n
        c.Add a(i)
    Next
Done:
    Set SKW_ValFonts = c
End Function
