Attribute VB_Name = "SKW_Allowed"
' =====================================================================
' Stationkeeper Tools: what each column of a standards workbook accepts (1.76.0, B29).
'   The twin of the Stationkeeper app's bookguard.py (accepts, says, message, understood, line): the same lists, the
'   same limits and the same words, so New Workbook, Check This Workbook and the app refuse and report the same cells.
'   A change here is a change there. test/fixtures/allowed.txt and wrong cells.txt are written by the app's own code.
' A cell is never changed. A column or a tab of the person's own accepts anything.
' =====================================================================
Option Explicit

Public Const SKW_ALLOWED_TAB As String = "Allowed values"
Public Const SKW_ALLOWED_ABOUT As String = "The tools write this tab each time they save the workbook; the drop-downs on the other tabs read it. " & _
    "A change made here is written over."

' The tabs both tools read rows from and check.
Private Const KNOWN_TABS As String = "|styles|table looks|table types|heading numbering|list numbering|page setups|captions|fonts allowed|fields|" & _
    "phrases|authors|compliance words|piece types|document types|suggestion rules|rules|"
' Columns that hold TRUE, FALSE or nothing.
Private Const SWITCHES As String = "|Show in menu|Required|Bold|Italic|All caps|Small caps|Hidden text|Strikethrough|Double strikethrough|Do not check spelling|" & _
    "Keep with next|Keep lines together|Page break before|Widow control|No hyphenation|No space between paragraphs of the same style|Automatically update|Locked|" & _
    "Show in the Styles gallery|Semi-hidden|Unhide when used|Repeat as header row|One cell across the table|Rows may break across pages|" & _
    "Continues from the part before|Include chapter number|Also in the Quick Parts gallery|"
' Switches read as yes and no too: the kinds of row a table type has, and a page setup's two.
Private Const LOOSE As String = "|Has caption row|Has header row|Has second header row|Has subhead rows|Has subtotal rows|Has total row|Has notes row|" & _
    "Rows may be left as they are|Page numbers restart|Header and footer continue from the section before|"
' A number column's limits, Word's own: a size from 1 to 1638 pt, a distance up to 22 in, which is 1584 pt.
Private Const LIMITS_A As String = "|size (pt)=1:1638|min size (pt)=1:1638|max size (pt)=1:1638|space before (pt)=0:1584|space after (pt)=0:1584|" & _
    "line spacing (lines, or pt if exact)=0.06:1584|left indent (pt)=-1584:1584|right indent (pt)=-1584:1584|first line (pt)=0:1584|hanging (pt)=0:1584|" & _
    "character spacing (pt)=-1584:1584|kerning from (pt)=0:1638|order in the gallery=0:99|width (%)=1:600|cell margin top (pt)=0:1584|" & _
    "cell margin bottom (pt)=0:1584|cell margin left (pt)=0:1584|cell margin right (pt)=0:1584"
Private Const LIMITS_B As String = "|number at (in)=0:22|text at (in)=0:22|left indent (in)=0:22|hanging (in)=0:22|paper width (in)=0.1:22|paper height (in)=0.1:22|" & _
    "top margin (in)=0:22|bottom margin (in)=0:22|left margin (in)=0:22|right margin (in)=0:22|header distance (in)=0:22|footer distance (in)=0:22|" & _
    "level=1:9|chapter level=1:9|"
Private Const SETTING_SAYS As String = "or = and the name of a row on the Settings tab, typed as text ('=table_size)"

' The choices a column offers in its drop-down, as a,b,c; "" for none. Only words both tools read are offered.
' Moved here from SKW_Workbooks (1.25.0, 1.31.0: the words of the column lists page, "Agreed 2026-12-03").
Public Function SKW_Choices(ByVal tabName As String, ByVal col As String) As String
    Dim t As String
    t = LCase$(Trim$(tabName))
    Select Case t & "|" & col
        Case "styles|Type": SKW_Choices = "Paragraph,Character,Table,List"
        Case "styles|Outline level": SKW_Choices = "Body Text,Level 1,Level 2,Level 3,Level 4,Level 5,Level 6,Level 7,Level 8,Level 9"
        Case "styles|Superscript or subscript": SKW_Choices = "Superscript,Subscript"
        Case "styles|Theme font": SKW_Choices = "Body,Headings"
        Case "table looks|Vertical alignment": SKW_Choices = "Top,Center,Bottom"
        Case "table types|Caption position": SKW_Choices = "Above,Below"
        Case "captions|Separator", "page numbering|Separator": SKW_Choices = "Hyphen,Period,Colon,Em dash,En dash"
    End Select
    If Len(SKW_Choices) > 0 Then Exit Function
    If InStr(1, SWITCHES, "|" & col & "|", vbBinaryCompare) > 0 Or InStr(1, LOOSE, "|" & col & "|", vbBinaryCompare) > 0 Then SKW_Choices = "TRUE,FALSE": Exit Function
    Select Case LCase$(col)
        Case "level": If t = "phrases" Then SKW_Choices = "Banned,Avoid"
        Case "status": SKW_Choices = "Approved,Draft,Retired"
        Case "alignment": SKW_Choices = IIf(t = "table types", "Left,Centered,Right", "Left,Centered,Right,Justified")
        Case "line rule": SKW_Choices = "Multiple,Exactly,At least"
        Case "orientation": SKW_Choices = "Portrait,Landscape"
        Case "used for": SKW_Choices = "body,heading,table,caption,header and footer,footnote,graphic,any"
    End Select
End Function

Public Function SKW_KnownTab(ByVal tabName As String) As Boolean
    SKW_KnownTab = (InStr(1, KNOWN_TABS, "|" & LCase$(Trim$(tabName)) & "|", vbBinaryCompare) > 0)
End Function

' "choice", "switch", "number" or "form" (tab stops and borders: read, never refused in Excel), or "" for a column that
' accepts anything. anyTab: also the tabs only the macros read (Page numbering, Quick Parts, Pages, Templates).
Public Function SKW_AllowedKind(ByVal tabName As String, ByVal col As String, Optional ByVal anyTab As Boolean = False) As String
    Dim ch As String
    col = Trim$(col)
    If Len(col) = 0 Then Exit Function
    If Not anyTab And Not SKW_KnownTab(tabName) Then Exit Function
    ch = SKW_Choices(tabName, col)
    If ch = "TRUE,FALSE" Then SKW_AllowedKind = "switch": Exit Function
    If Len(ch) > 0 Then SKW_AllowedKind = "choice": Exit Function
    If LCase$(Trim$(tabName)) = "styles" And Len(FormSays(col)) > 0 Then SKW_AllowedKind = "form": Exit Function
    If Len(LimitsOf(tabName, col)) > 0 Then SKW_AllowedKind = "number"
End Function

' "low:high" for a number column of the agreed layout, or "".
Private Function LimitsOf(ByVal tabName As String, ByVal col As String) As String
    Dim s As String, p As Long
    If Not SKW_KnownTab(tabName) Then Exit Function
    If InStr(1, "|" & SKW_BookColumns(tabName, "Global Standards") & "|", "|" & col & "|", vbBinaryCompare) = 0 Then Exit Function
    s = LIMITS_A & LIMITS_B
    p = InStr(1, s, "|" & LCase$(col) & "=", vbBinaryCompare)
    If p = 0 Then Exit Function
    p = p + Len(col) + 2
    LimitsOf = Mid$(s, p, InStr(p, s, "|") - p)
End Function

Private Function FormSays(ByVal col As String) As String
    Select Case col
        Case "Tab stops": FormSays = "stops such as ""0.5; 3.25 Center; 6.5 Right Dots"""
        Case "Border above", "Border below", "Border left", "Border right": FormSays = "a line such as ""0.5, 1F3864"" or ""0.5, 1F3864, Double, 4"", or None"
    End Select
End Function

' What the column accepts, in words ("" for one that accepts anything).
Public Function SKW_AllowedSays(ByVal tabName As String, ByVal col As String, Optional ByVal anyTab As Boolean = False) As String
    Dim w As Variant, i As Long, lim As String, s As String
    col = Trim$(col)
    Select Case SKW_AllowedKind(tabName, col, anyTab)
        Case "form": SKW_AllowedSays = FormSays(col)
        Case "number"
            lim = LimitsOf(tabName, col)
            s = "a number from " & Left$(lim, InStr(lim, ":") - 1) & " to " & Mid$(lim, InStr(lim, ":") + 1)
            If Right$(col, 4) = "(pt)" Or Right$(col, 4) = "(in)" Then
                s = s & " " & Right$(col, 4)
            ElseIf Right$(col, 3) = "(%)" Then
                s = s & " (%)"
            End If
            SKW_AllowedSays = s
        Case "choice", "switch"
            w = Split(SKW_Choices(tabName, col), ",")
            For i = LBound(w) To UBound(w)
                If i > LBound(w) Then s = s & IIf(i = UBound(w), " or ", ", ")
                s = s & w(i)
            Next
            SKW_AllowedSays = s
    End Select
End Function

' Excel's own message when a value is refused (at most 255 characters).
Public Function SKW_AllowedMessage(ByVal tabName As String, ByVal col As String, Optional ByVal anyTab As Boolean = False) As String
    Dim s As String
    s = col & " accepts " & SKW_AllowedSays(tabName, col, anyTab)
    If SKW_AllowedKind(tabName, col, anyTab) = "number" Then s = s & ", " & SETTING_SAYS
    s = s & ". Or leave the cell blank."
    If Len(s) > 255 Then s = col & ": see its row on the " & SKW_ALLOWED_TAB & " tab. Or leave the cell blank."
    SKW_AllowedMessage = s
End Function

' The rule a number column's cells keep to, for the cell at (a number inside the limits, or = and a Settings name, as
' words or typed as a formula). Written for Excel itself: a file written outside Excel needs _xlfn.ISFORMULA.
Public Function SKW_AllowedFormula(ByVal tabName As String, ByVal col As String, ByVal at As String) As String
    Dim lim As String
    lim = LimitsOf(tabName, Trim$(col))
    If Len(lim) = 0 Then Exit Function
    SKW_AllowedFormula = "=IF(ISFORMULA(" & at & "),TRUE,OR(AND(ISNUMBER(" & at & ")," & at & ">=" & Left$(lim, InStr(lim, ":") - 1) & "," & _
        at & "<=" & Mid$(lim, InStr(lim, ":") + 1) & "),LEFT(" & at & ",1)=""=""))"
End Function

' The Allowed values tab's row for a column: the tab, the column, what it accepts and its words, with a tab mark between; "" for none.
Public Function SKW_AllowedRow(ByVal tabName As String, ByVal col As String) As String
    Dim k As String, s As String
    k = SKW_AllowedKind(tabName, col)
    If Len(k) = 0 Then Exit Function
    s = tabName & vbTab & col & vbTab & SKW_AllowedSays(tabName, col)
    If k = "choice" Or k = "switch" Then s = s & vbTab & Replace(SKW_Choices(tabName, col), ",", vbTab)
    SKW_AllowedRow = s
End Function

' A cell as it was typed, in the app's words: f is the cell's formula text, v its value.
Public Function SKW_TypedText(ByVal v As Variant, ByVal f As Variant) As String
    Dim s As String
    If Not IsError(f) Then
        If Left$(CStr(f), 1) = "=" Or IsError(v) Then SKW_TypedText = Trim$(CStr(f)): Exit Function
    End If
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    Select Case VarType(v)
        Case vbBoolean: SKW_TypedText = IIf(v, "TRUE", "FALSE")
        Case vbDate: SKW_TypedText = Format$(v, "yyyy-mm-dd hh:nn:ss")
        Case vbString: SKW_TypedText = Trim$(v)
        Case Else
            s = Trim$(Str$(v))                       ' always a point, whatever the PC's settings
            If Left$(s, 1) = "." Then s = "0" & s
            If Left$(s, 2) = "-." Then s = "-0" & Mid$(s, 2)
            SKW_TypedText = s
    End Select
End Function

' True when the tools can use the cell (a blank cell always; any letter case; the older words still read; in a number
' column, = and a name, which is a row of the Settings tab). settings: those rows' names as |a|b|, or "" when not known.
Public Function SKW_Understood(ByVal tabName As String, ByVal col As String, ByVal typed As String, Optional ByVal settings As String = "") As Boolean
    Dim t As String, lim As String, bad As String, nm As String
    SKW_Understood = True
    typed = Trim$(typed)
    If Len(typed) = 0 Then Exit Function
    col = Trim$(col)
    Select Case SKW_AllowedKind(tabName, col)
        Case "form"
            If Left$(typed, 1) = "[" Or Left$(typed, 1) = "{" Then Exit Function      ' the app's older bracket form
            If col = "Tab stops" Then
                Call SKW_TabStopsRead(typed, bad)
                SKW_Understood = (Len(bad) = 0)
            Else
                SKW_Understood = BorderKnown(typed)
            End If
        Case "number"
            lim = LimitsOf(tabName, col)
            If Left$(typed, 1) = "=" Then
                nm = Trim$(Mid$(typed, 2))
                If Not IsName(nm) Then
                    SKW_Understood = False
                ElseIf Len(settings) > 0 Then
                    SKW_Understood = (InStr(1, settings, "|" & nm & "|", vbBinaryCompare) > 0)
                End If
            ElseIf IsNumberText(typed) Then
                SKW_Understood = (Val(typed) >= Val(lim) And Val(typed) <= Val(Mid$(lim, InStr(lim, ":") + 1)))
            Else
                SKW_Understood = False
            End If
        Case "switch"
            t = LCase$(OneSpace(typed))
            If t = "true" Or t = "false" Then Exit Function
            SKW_Understood = False
            If InStr(1, LOOSE, "|" & col & "|", vbBinaryCompare) > 0 Then SKW_Understood = (InStr(1, "|yes|no|y|n|1|0|", "|" & t & "|") > 0)
        Case "choice"
            t = LCase$(OneSpace(typed))
            If InStr(1, "," & LCase$(SKW_Choices(tabName, col)) & ",", "," & t & ",", vbBinaryCompare) > 0 And InStr(t, ",") = 0 Then Exit Function
            nm = OlderWords(LCase$(col))
            SKW_Understood = (InStr(1, nm, "|" & t & "|", vbBinaryCompare) > 0 Or InStr(1, nm, "|" & Replace(t, " ", "") & "|", vbBinaryCompare) > 0)
    End Select
End Function

' The older words a choice column still takes: never refused.
Private Function OlderWords(ByVal col As String) As String
    Select Case col
        Case "alignment": OlderWords = "|center|both|"
        Case "line rule": OlderWords = "|exact|atleast|"
        Case "vertical alignment": OlderWords = "|centered|"
        Case "theme font": OlderWords = "|+body|+headings|"
        Case "outline level": OlderWords = "|bodytext|level1|level2|level3|level4|level5|level6|level7|level8|level9|"
        Case "type": OlderWords = "|numbering|"
        Case "separator": OlderWords = "|-|.|:|" & ChrW$(8212) & "|" & ChrW$(8211) & "|emdash|endash|"
        Case "used for": OlderWords = "|headings|tables|captions|header_footer|footnotes|graphics|"
    End Select
End Function

' A border both tools know. The app keeps any width up to 12 points, as a Word file can hold one; the widths of Word's
' own menus are checked beside this, by SKW_BorderRead.
Private Function BorderKnown(ByVal s As String) As Boolean
    Dim a() As String, w As String, bad As String, sep As String, rest As String
    If LCase$(s) = "none" Or LCase$(s) = "nil" Then BorderKnown = True: Exit Function
    sep = IIf(InStr(s, ",") > 0, ",", " ")
    If sep = " " Then s = OneSpace(s)
    a = Split(s, sep)
    If UBound(a) < 1 Then Exit Function
    w = Trim$(Replace(LCase$(a(0)), "pt", ""))
    If Not IsNumberText(w) Then Exit Function
    If Val(w) <= 0 Or Val(w) > 12 Then Exit Function
    rest = Mid$(s, Len(a(0)) + 1)
    Call SKW_BorderRead("1" & rest, bad)
    BorderKnown = (Len(bad) = 0)
End Function

Private Function IsName(ByVal s As String) As Boolean
    Dim i As Long, ch As String
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If Not ((ch >= "A" And ch <= "Z") Or (ch >= "a" And ch <= "z") Or ch = "_" Or (i > 1 And ch >= "0" And ch <= "9")) Then Exit Function
    Next
    IsName = True
End Function

' Digits with one point at most, a sign before, and a power of ten after: what the app reads as a number. Never a comma or a unit.
Private Function IsNumberText(ByVal s As String) As Boolean
    Dim i As Long, ch As String, digits As Long, dots As Long, p As Long, e As String
    s = LCase$(Trim$(s))
    p = InStr(s, "e")
    If p > 0 Then
        e = Mid$(s, p + 1)
        s = Left$(s, p - 1)
        If Left$(e, 1) = "+" Or Left$(e, 1) = "-" Then e = Mid$(e, 2)
        If Len(e) = 0 Or Len(e) > 3 Then Exit Function
        For i = 1 To Len(e)
            If InStr("0123456789", Mid$(e, i, 1)) = 0 Then Exit Function
        Next
    End If
    If Left$(s, 1) = "+" Or Left$(s, 1) = "-" Then s = Mid$(s, 2)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch = "." Then
            dots = dots + 1
        ElseIf InStr("0123456789", ch) > 0 Then
            digits = digits + 1
        Else
            Exit Function
        End If
    Next
    IsNumberText = (digits > 0 And dots <= 1)
End Function

Private Function OneSpace(ByVal s As String) As String
    s = Trim$(s)
    Do While InStr(s, "  ") > 0: s = Replace(s, "  ", " "): Loop
    OneSpace = s
End Function

' The column a row of the tab is known by, as the app knows it.
Public Function SKW_AllowedKey(ByVal tabName As String) As String
    Select Case LCase$(Trim$(tabName))
        Case "phrases", "suggestion rules": SKW_AllowedKey = "Phrase"
        Case "compliance words": SKW_AllowedKey = "Word"
        Case "piece types": SKW_AllowedKey = "Key"
        Case "rules": SKW_AllowedKey = "ID"
        Case Else: SKW_AllowedKey = "Name"
    End Select
End Function

' One cell the tools cannot use, in a sentence, word for word as the app says it.
Public Function SKW_AllowedLine(ByVal tabName As String, ByVal rowNo As Long, ByVal rowName As String, ByVal col As String, ByVal typed As String) As String
    SKW_AllowedLine = tabName & ", row " & rowNo & IIf(Len(rowName) > 0, " (" & rowName & ")", "") & ", " & col & ": """ & typed & """ was typed. It accepts " & _
        SKW_AllowedSays(tabName, col) & "."
End Function
