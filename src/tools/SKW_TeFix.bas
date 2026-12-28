Attribute VB_Name = "SKW_TeFix"
' =====================================================================
' Stationkeeper Tools: Fix Dashes and Numbers (1.50.0; TE5 and TE6 of claude/stationkeeper-technical-editing-direction.md,
' "Later groups", with Stationkeeper 4.262.0 to 4.264.0).
' His cards of 2026-12-20: G6-1 "Closed em dash (Chicago)", G6-2 "Both allowed, one per draft", G7 "Closed (Chicago),
' with exceptions"; his answer of 2026-12-18 Q7 "Tracked for words, plain for marks" and the direction's "list, tick,
' fix; plain edits, one Undo".
'   FixDashesAndNumbers  opens a window beside the document that lists, in groups, what the Stationkeeper app's Copy
'                        Review fixes in numbers, dashes, hyphens and units: break dashes (-- or a spaced hyphen to the
'                        dash Rules says), number ranges (an en dash; from 10 to 20), e.g. and i.e. with a comma, periods
'                        and commas inside quotation marks and US or U.S. as Rules allows, prefixes closed up (non-linear
'                        to nonlinear), -ly words and compounds (highly reliable; real-time data, data in real time), unit
'                        symbols (KHZ to kHz, kgs to kg), numbers before units (five kg to 5 kg), data rates and unit
'                        powers (1.54.0: in^3 loses the ^ and the 3 is set superscript). Nothing is ticked at the start. Tick and press Fix: the changes are plain edits in one Undo step.
' The same rules as the app (techlater.py and techforms.py). The values come from the Rules tab the linked effort carries
' (dash_break, us_form, prefix_closed, data_rate), or the Global Standards workbook's Rules tab, else Chicago's. A rule
' that is not in use (a customer exception on Rules) is left out. Identifiers such as FAR 52.212-4 are never changed.
' The body, footnotes and endnotes are read; headings, tables and tables of contents are left alone, except for unit
' powers, which are fixed in tables and headings too (units are written in spec tables), as the app's Copy Review does.
' Unit powers (1.54.0, M-UP of the direction's "Unit powers written with a caret", with Stationkeeper 4.279.0; his cards of
' 2026-12-21 16:42 MT "After a unit only" and 16:43 MT "Superscript formatting"): a unit symbol, ^ and a whole number
' (a minus sign allowed), no space: in^3, m^2, ft^2, s^-1. x^2 is left alone. Fix drops the ^ and sets the power
' superscript (Font > Superscript), not the raised-3 character.
' The window (frmSKWTeFix) calls the functions here; the tests call them too.
' =====================================================================
Option Explicit

Private Const GROUPS As String = "dash|range|punct|pref|comp|usym|unum|rate|upow"
Private Const PREFIXES As String = "anti|bi|co|counter|extra|hyper|infra|inter|intra|macro|micro|mini|multi|non|over|post|pre|pseudo|re|semi|sub|super|trans|ultra|un|under"
Private Const HYPHEN_MODE As String = "non|multi|anti|semi|pseudo|ultra"
Private Const OTHER_WORD As String = "|re-cover|re-sign|re-create|re-form|re-press|re-collect|re-count|re-lease|re-mark|re-serve|re-sort|re-treat|re-solve|re-act|re-strain|re-dress|re-cord|re-store|co-op|un-ionized|re-pair|re-present|re-search|re-tire|re-turn|re-fuse|"
Private Const NOT_LY As String = "|early|only|family|friendly|daily|weekly|monthly|yearly|hourly|quarterly|nightly|likely|unlikely|lonely|lovely|costly|timely|orderly|elderly|holy|ugly|supply|apply|reply|multiply|rally|jolly|silly|bodily|assembly|anomaly|fly|ally|rely|comply|imply|deadly|kindly|lively|scholarly|stately|worldly|leisurely|homely|lowly|curly|oily|hilly|chilly|melancholy|manly|fatherly|motherly|neighborly|beastly|ghastly|heavenly|cowardly|sickly|butterfly|firefly|poly|belly|bully|jelly|tally|dolly|folly|gully|sully|"
Private Const COMPOUNDS As String = "real time|long term|short term|near term|high level|low level|end to end|state of the art|low risk|high risk|full scale|large scale|small scale|mission critical|open source|high performance|low cost|high quality|full time|part time|up to date|day to day|off the shelf|fault tolerant|cost effective|well known|best value|first time|time critical"
Private Const NOT_NOUN As String = "|and|or|but|nor|to|of|in|on|at|for|with|by|as|from|into|than|the|a|an|is|are|was|were|be|been|it|we|they|that|which|who|this|these|so|if|when|while|then|also|only|not|will|can|may|must|should|would|could|has|have|had|do|does|did|our|its|their|"
Private Const STARTERS As String = "|the|we|our|this|these|that|those|it|they|each|every|a|an|all|its|their|there|he|she|you|i|no|one|some|most|many|both|in|on|at|for|with|as|by|if|when|after|before|since|while|however|then|also|to|from|because|although|"
Private Const IDENT As String = "(?:\b(?:FAR|DFARS|MIL|STD|DoD[DI]?|DOD[DI]?|No\.?|Nos\.?|Part|Clause|Form|DD|SF|ISO|IEEE|RFC|NIST|SP|CLIN|SLIN|Rev\.?|Model|Serial|Phone|Tel\.?|ext\.?|Ext\.?|Lot|Contract|Order|TO|AR|AFI|FIPS|ANSI|AS|DID|DI|CDRL)|[A-Z]{2,}[-/]?)\s*$"
Private Const UNITS_AFTER As String = "^\s*(?:%|percent\b|kg\b|g\b|km\b|cm\b|mm\b|m\b|mi\b|ft\b|lb\b|V\b|kV\b|W\b|kW\b|MW\b|A\b|Hz\b|kHz\b|MHz\b|GHz\b|dB\b|dBm\b|s\b|ms\b|min\b|h\b|hr\b|hrs\b|K\b|Mbps\b|Gbps\b|kbps\b|MB\b|GB\b|TB\b|psi\b|days?\b|weeks?\b|months?\b|years?\b|hours?\b|minutes?\b|seconds?\b)"
Private Const RANGE_BEFORE As String = "\b(?:pages?|pp?\.|ages?|years?|days?|weeks?|months?|hours?|steps?|levels?|items?|paragraphs?|chapters?|FY|CY|Q)\s*$"
Private Const LABEL_BEFORE As String = "\b(?:Figures?|Figs?\.?|Tables?|Exhibits?|Sections?|Appendix|Appendices|Attachments?)\s*"     ' the number after one is its own, never a range (Table 2-1)
Private Const CAPS_SYMBOLS As String = "|KHZ|MHZ|GHZ|THZ|HZ|KG|KWH|MBPS|GBPS|KBPS|DBM|DBI|DBW|KPA|MPA|"
Private Const POWER_UNITS As String = "kHz|MHz|GHz|THz|Hz|kWh|dBm|dBi|dBW|dB|kPa|MPa|Pa|Mbps|Gbps|kbps|kg|km|cm|mm|ms|in|ft|yd|mi|lb|kW|kV|m|s|h|W|V"
Private Const SPELLED As String = "one|two|three|four|five|six|seven|eight|nine|ten|eleven|twelve|fifteen|twenty|fifty|hundred"

Private mItems As Collection        ' each a Dictionary: key, grp, text, fix, words, story, at, page, ticked
Private mStories As Collection
Private mDoc As Object
Private mClaimed As Object          ' "story|position" of each character already in an item
Private mKept As Object             ' forms the Style Sheet writes (lower case)

Public Function SKW_TfGroupName(ByVal grp As String) As String
    Select Case grp
        Case "dash": SKW_TfGroupName = "Break dashes"
        Case "range": SKW_TfGroupName = "Number ranges"
        Case "punct": SKW_TfGroupName = "e.g., quotation marks and US"
        Case "pref": SKW_TfGroupName = "Prefixes"
        Case "comp": SKW_TfGroupName = "-ly words and compounds"
        Case "usym": SKW_TfGroupName = "Unit symbols"
        Case "unum": SKW_TfGroupName = "Numbers before units"
        Case "rate": SKW_TfGroupName = "Data rates"
        Case "upow": SKW_TfGroupName = "Unit powers"
    End Select
End Function

' ---------------------------------------------------------------------
' The rules in use
' ---------------------------------------------------------------------
Private Function RFld(ByVal r As Object, ByVal k As String) As String
    If r Is Nothing Then Exit Function
    If r.Exists(k) Then RFld = Trim$(r(k))
End Function

' A writing rule's value on the Rules tab (the linked effort's, else the Global Standards workbook's), else dflt.
Public Function SKW_TeRuleValue(ByVal ruleId As String, ByVal dflt As String) As String
    Dim r As Object
    SKW_TeRuleValue = dflt
    For Each r In SKW_Rows("Rules")
        If LCase$(RFld(r, "id")) = LCase$(ruleId) Then
            If Len(RFld(r, "value")) > 0 Then SKW_TeRuleValue = RFld(r, "value")
            Exit Function
        End If
    Next
End Function

' The forms a value allows ("US; U.S." -> 2), trimmed, as a "|a|b|" list.
Public Function SKW_TeForms(ByVal v As String) As String
    Dim x As Variant, s As String
    For Each x In Split(v, ";")
        If Len(Trim$(x)) > 0 Then s = s & "|" & Trim$(x)
    Next
    SKW_TeForms = s & "|"
End Function

Private Function NForms(ByVal forms As String) As Long
    NForms = UBound(Split(forms, "|")) - 1
End Function

' ---------------------------------------------------------------------
' Reading
' ---------------------------------------------------------------------
Private Function Rx(ByVal pat As String, Optional ByVal ic As Boolean = False) As Object
    Set Rx = SKW_TeRx(pat, ic)
End Function

Private Function Hits(ByVal pat As String, ByVal t As String, Optional ByVal ic As Boolean = False) As Long
    Hits = Rx(pat, ic).Execute(t).Count
End Function

' True when the words right before a number make it an identifier (FAR 52, Form 254), not a count.
Public Function SKW_TeIdent(ByVal before As String) As Boolean
    SKW_TeIdent = Hits(IDENT, Right$(before, 16)) > 0 Or Hits("\d\.\d+\.\s*$", Right$(before, 16)) > 0
End Function

Private Function OneLine(ByVal s As String) As String
    s = Replace(Replace(Replace(Replace(Replace(s, vbCr, " "), vbLf, " "), Chr$(11), " "), Chr$(7), " "), vbTab, " ")
    OneLine = Trim$(s)
End Function

Private Function Around(ByVal t As String, ByVal at As Long, ByVal n As Long) As String
    Dim a As Long
    a = at - 25
    If a < 0 Then a = 0
    Around = OneLine(Mid$(t, a + 1, at - a) & "[" & Mid$(t, at + 1, n) & "]" & Mid$(t, at + n + 1, 25))
End Function

Private Function Cap(ByVal w As String) As String
    Cap = UCase$(Left$(w, 1)) & Mid$(w, 2)
End Function

' The group of a rule in this window.
Private Function GroupOf(ByVal rule As String) As String
    Select Case rule
        Case "dash_break": GroupOf = "dash"
        Case "range_from", "range_dash": GroupOf = "range"
        Case "eg_comma", "quote_punct", "us_form": GroupOf = "punct"
        Case "prefix_closed": GroupOf = "pref"
        Case "ly_hyphen", "compound_mod": GroupOf = "comp"
        Case "unit_symbol": GroupOf = "usym"
        Case "unit_numeral": GroupOf = "unum"
        Case "data_rate": GroupOf = "rate"
        Case "unit_power": GroupOf = "upow"
    End Select
End Function

' One change: the text at (story, base + at, n) becomes fix. Skipped when any of its characters is in an item already or
' the document's text there is not what was read.
Private Sub AddFix(ByVal rule As String, ByVal sIdx As Long, ByVal base As Long, ByVal t As String, ByVal at As Long, _
                   ByVal n As Long, ByVal fixTo As String, Optional ByVal note As String = "", Optional ByVal supFrom As Long = -1)
    Dim i As Long, r As Object, x As Object, span As String
    If n <= 0 Then Exit Sub
    span = Mid$(t, at + 1, n)
    If span = fixTo Then Exit Sub
    For i = 0 To n - 1
        If mClaimed.Exists(sIdx & "|" & (base + at + i)) Then Exit Sub
    Next
    Set r = mStories(sIdx).Duplicate
    If Not SKW_TeSpan(r, base, t, at, n) Then Exit Sub
    For i = 0 To n - 1
        mClaimed(sIdx & "|" & (base + at + i)) = 1
    Next
    Set x = CreateObject("Scripting.Dictionary")
    x("key") = "f" & (mItems.Count + 1)
    x("grp") = GroupOf(rule)
    x("rule") = rule                   ' 1.59.0: the app's name for the rule (the Technical Edit window counts by it)
    x("st") = r.StoryType
    x("text") = OneLine(span)
    x("raw") = span
    x("fix") = fixTo
    x("words") = Around(t, at, n) & "  ->  " & OneLine(fixTo) & IIf(Len(note) > 0, "  (" & note & ")", "")
    x("story") = sIdx: x("at") = r.Start
    x("page") = ""
    x("ticked") = False
    x("sup") = supFrom                 ' 1.54.0: the fix's characters from here on are set superscript
    mItems.Add x
End Sub

Private Function IsSkipped(ByVal p As Object) As Boolean
    On Error Resume Next
    IsSkipped = True
    If LCase$(p.Style.NameLocal) Like "toc*" Then Exit Function
    If p.OutlineLevel <> wdOutlineLevelBodyText Then Exit Function
    If p.Range.Tables.Count > 0 Then Exit Function
    IsSkipped = False
End Function

' The Style Sheet's own forms (its right forms and known words): a prefix written there hyphenated is kept.
Private Sub ReadKept()
    Dim r As Object
    Set mKept = CreateObject("Scripting.Dictionary")
    For Each r In SKW_Rows("Style terms")
        If Len(RFld(r, "write")) > 0 Then mKept(LCase$(RFld(r, "write"))) = 1
    Next
    For Each r In SKW_Rows("Known words")
        If Len(RFld(r, "word")) > 0 Then mKept(LCase$(RFld(r, "word"))) = 1
    Next
End Sub

Private Function Known(ByVal w As String) As Boolean
    On Error Resume Next
    Known = Application.CheckSpelling(w)
End Function

' ---------------------------------------------------------------------
' The checks, one paragraph at a time
' ---------------------------------------------------------------------
Private Sub Dashes(ByVal sIdx As Long, ByVal base As Long, ByVal t As String, ByVal way As String)
    Dim m As Object, en As String, em As String, prev As String, nxt As String, pat As String, want As String
    en = ChrW(8211): em = ChrW(8212)
    prev = "[A-Za-z,)" & ChrW(8217) & ChrW(8221) & "']"
    nxt = "(?=[A-Za-z(" & ChrW(8220) & ChrW(8216) & "'""])"
    If way = "Spaced en dash" Then
        pat = "(" & prev & ")( ?-- ?| - | " & em & " ?|" & em & " |" & em & ")" & nxt
        want = " " & en & " "
    Else
        pat = "(" & prev & ")( ?-- ?| - | " & en & " | " & em & " ?|" & em & " )" & nxt
        want = em
    End If
    If UCase$(t) = t Then Exit Sub                       ' a line in capitals: a title's separator is left
    For Each m In Rx(pat).Execute(t)
        AddFix "dash_break", sIdx, base, t, m.FirstIndex + 1, Len(m.SubMatches(1)), want
    Next
End Sub

Private Sub Ranges(ByVal sIdx As Long, ByVal base As Long, ByVal t As String, ByVal doFrom As Boolean, ByVal doDash As Boolean)
    Dim m As Object, a As Long, before As String, hit As String, sure As Boolean, lbl As Boolean, en As String, em As String
    en = ChrW(8211): em = ChrW(8212)
    If doFrom Then
        For Each m In Rx("\b(from|between)(\s+)(\d+(?:\.\d+)?)(\s*[-" & en & em & "]\s*)(\d+(?:\.\d+)?)(?![\w\-])", True).Execute(t)
            a = m.FirstIndex + Len(m.SubMatches(0)) + Len(m.SubMatches(1))
            AddFix "range_from", sIdx, base, t, a, Len(m.SubMatches(2)) + Len(m.SubMatches(3)) + Len(m.SubMatches(4)), _
                m.SubMatches(2) & IIf(LCase$(m.SubMatches(0)) = "from", " to ", " and ") & m.SubMatches(4)
        Next
    End If
    If Not doDash Then Exit Sub
    For Each m In Rx("(^|[^\w.,/\-" & en & "])(\d+(?:\.\d+)?)-(\d+(?:\.\d+)?)(?![\w/\-]|\.\d)").Execute(t)
        a = m.FirstIndex + Len(m.SubMatches(0))
        hit = m.SubMatches(1) & "-" & m.SubMatches(2)
        before = Left$(t, a)
        If Len(before) > 16 Then before = Right$(before, 16)
        If Hits(IDENT, before) = 0 And Hits("\d\.\d+\.\s*$", before) = 0 And Hits("^\d{3}-\d{4}$", hit) = 0 And _
           Hits("\b(?:from|between)\s*$", before, True) = 0 And Hits(LABEL_BEFORE & "$", Left$(t, a), True) = 0 Then
            sure = (Hits("^(?:1[5-9]|20)\d\d$", m.SubMatches(1)) > 0 And Hits("^(?:1[5-9]|20)\d\d$", m.SubMatches(2)) > 0) Or _
                   Hits(UNITS_AFTER, Mid$(t, a + Len(hit) + 1)) > 0 Or Hits(RANGE_BEFORE, Left$(t, a), True) > 0
            ' a later number in a label's list (Tables 2-1, 2-2 and 2-4; Tables 2-1 to 2-6) is its own too
            If Not sure Then lbl = Hits(LABEL_BEFORE & "(?:[A-Z]?\d+(?:[.\-]\d+)*\s*(?:,\s*and\b|,|and\b|to\b|through\b|" & en & ")\s*)+$", Left$(t, a), True) > 0 Else lbl = False
            If Not lbl Then AddFix "range_dash", sIdx, base, t, a, Len(hit), m.SubMatches(1) & en & m.SubMatches(2), IIf(sure, "", "check it is a range, not a code")
        End If
    Next
End Sub

' The quotation mark a period or comma moves inside of, as the quotes rule has it (1.59.0): one edit makes both right.
Private Function Closing(ByVal q As String, ByVal quoteWay As String) As String
    Closing = q
    If quoteWay = "Smart" Then Closing = ChrW(8221)
    If quoteWay = "Straight" Then Closing = """"
End Function

Private Sub Punct(ByVal sIdx As Long, ByVal base As Long, ByVal t As String, ByVal usMinor As String, _
                  ByVal doEg As Boolean, ByVal doQuote As Boolean, ByVal quoteWay As String)
    Dim m As Object, nb As String, rq As String, a As Long, rest As String, nx As Object, fixTo As String
    nb = ChrW(160): rq = ChrW(8221)
    If doEg Then
        For Each m In Rx("\b(e\.g\.|i\.e\.)(?=[ " & nb & "]+[\w(" & ChrW(8220) & """])", True).Execute(t)
            AddFix "eg_comma", sIdx, base, t, m.FirstIndex, Len(m.Value), m.Value & ","
        Next
    End If
    If doQuote Then
        For Each m In Rx("([A-Za-z.!?%)])([" & rq & """])([.,])").Execute(t)       ' after a numeral, 12" is an inch mark
            AddFix "quote_punct", sIdx, base, t, m.FirstIndex + 1, 2, m.SubMatches(2) & Closing(m.SubMatches(1), quoteWay)
        Next
    End If
    If Len(usMinor) = 0 Or UCase$(t) = t Then Exit Sub
    If usMinor = "U.S." Then
        For Each m In Rx("\bU\.\s?S\.(?!\s?A\b)").Execute(t)
            rest = Mid$(t, m.FirstIndex + Len(m.Value) + 1)
            fixTo = "US"
            If Len(Trim$(Replace(rest, vbCr, ""))) = 0 Then
                fixTo = "US."
            Else
                Set nx = Rx("^\s+[" & ChrW(8220) & """]?([A-Z][a-z]*)").Execute(rest)
                If nx.Count > 0 Then
                    If InStr(STARTERS, "|" & LCase$(nx(0).SubMatches(0)) & "|") > 0 Then fixTo = "US."
                End If
            End If
            AddFix "us_form", sIdx, base, t, m.FirstIndex, Len(m.Value), fixTo
        Next
    Else
        For Each m In Rx("(^|[^\w.])US(?![\w.])").Execute(t)
            a = m.FirstIndex + Len(m.SubMatches(0))
            AddFix "us_form", sIdx, base, t, a, 2, "U.S."
        Next
    End If
End Sub

Private Function PrefixAlt(ByVal list As String) As String
    Dim x As Variant, s As String
    For Each x In Split(list, "|")
        s = s & IIf(Len(s) > 0, "|", "") & x & "|" & Cap(CStr(x))
    Next
    PrefixAlt = s
End Function

Private Sub ClosePrefixes(ByVal sIdx As Long, ByVal base As Long, ByVal t As String, ByVal way As String)
    Dim m As Object, pre As String, rest As String, hit As String, a As Long
    If way = "Hyphenated" Then
        For Each m In Rx("\b(" & PrefixAlt(HYPHEN_MODE) & ")([a-z]{4,})\b").Execute(t)
            If Not mKept.Exists(LCase$(m.Value)) And Known(m.SubMatches(1)) Then
                AddFix "prefix_closed", sIdx, base, t, m.FirstIndex, Len(m.Value), m.SubMatches(0) & "-" & m.SubMatches(1)
            End If
        Next
        Exit Sub
    End If
    For Each m In Rx("(^|[^\w\-])(" & PrefixAlt(PREFIXES) & ")-([a-z][a-z]+)\b(?!-)").Execute(t)
        pre = m.SubMatches(1): rest = m.SubMatches(2)
        hit = pre & "-" & rest
        a = m.FirstIndex + Len(m.SubMatches(0))
        If mKept.Exists(LCase$(hit)) Then GoTo NextOne
        If (Right$(LCase$(pre), 1) = "a" Or Right$(LCase$(pre), 1) = "i") And Left$(rest, 1) = Right$(LCase$(pre), 1) Then GoTo NextOne
        If InStr(OTHER_WORD, "|" & LCase$(hit) & "|") > 0 Then GoTo NextOne       ' closed, it is another word: the app asks
        If Known(pre & rest) Then AddFix "prefix_closed", sIdx, base, t, a, Len(hit), pre & rest
NextOne:
    Next
End Sub

Private Sub HyphenCompounds(ByVal sIdx As Long, ByVal base As Long, ByVal t As String, ByVal doLy As Boolean, ByVal doComp As Boolean)
    Dim m As Object, c As Variant, nxt As String, a As Long
    If doLy Then
        For Each m In Rx("\b([A-Za-z]{2,}ly)-([a-z]{2,})\b").Execute(t)
            If InStr(NOT_LY, "|" & LCase$(m.SubMatches(0)) & "|") = 0 And Not mKept.Exists(LCase$(m.Value)) Then
                AddFix "ly_hyphen", sIdx, base, t, m.FirstIndex, Len(m.Value), m.SubMatches(0) & " " & m.SubMatches(1)
            End If
        Next
    End If
    If Not doComp Then Exit Sub
    For Each c In Split(COMPOUNDS, "|")
        If mKept.Exists(Replace(c, " ", "-")) Or mKept.Exists(CStr(c)) Then GoTo NextC
        For Each m In Rx("(^|[^\w\-])(" & Replace(c, " ", "-") & ")(?![\w\-])(?=\s*(?:[.,;:!?)]|$))", True).Execute(t)
            a = m.FirstIndex + Len(m.SubMatches(0))
            AddFix "compound_mod", sIdx, base, t, a, Len(m.SubMatches(1)), Replace(m.SubMatches(1), "-", " "), "open after its noun"
        Next
        For Each m In Rx("(^|[^\w\-])(" & Replace(c, " ", "\s+") & ")\s+([a-z][a-z]+)", True).Execute(t)
            nxt = LCase$(m.SubMatches(2))
            If InStr(NOT_NOUN, "|" & nxt & "|") = 0 And Right$(nxt, 2) <> "ly" Then
                a = m.FirstIndex + Len(m.SubMatches(0))
                AddFix "compound_mod", sIdx, base, t, a, Len(m.SubMatches(1)), Rx("\s+").Replace(m.SubMatches(1), "-"), "before its noun: " & nxt
            End If
        Next
NextC:
    Next
End Sub

Private Function SymbolCase(ByVal low As String) As String
    Select Case low
        Case "khz": SymbolCase = "kHz"
        Case "mhz": SymbolCase = "MHz"
        Case "ghz": SymbolCase = "GHz"
        Case "thz": SymbolCase = "THz"
        Case "hz": SymbolCase = "Hz"
        Case "kg": SymbolCase = "kg"
        Case "km": SymbolCase = "km"
        Case "kw": SymbolCase = "kW"
        Case "kv": SymbolCase = "kV"
        Case "kwh": SymbolCase = "kWh"
        Case "mbps": SymbolCase = "Mbps"
        Case "gbps": SymbolCase = "Gbps"
        Case "kbps": SymbolCase = "kbps"
        Case "db": SymbolCase = "dB"
        Case "dbm": SymbolCase = "dBm"
        Case "dbi": SymbolCase = "dBi"
        Case "dbw": SymbolCase = "dBW"
        Case "kpa": SymbolCase = "kPa"
        Case "mpa": SymbolCase = "MPa"
        Case "cm": SymbolCase = "cm"
        Case "mm": SymbolCase = "mm"
    End Select
End Function

Private Function Singular(ByVal low As String) As String
    Select Case low
        Case "kgs": Singular = "kg"
        Case "kms": Singular = "km"
        Case "cms": Singular = "cm"
        Case "mms": Singular = "mm"
        Case "lbs": Singular = "lb"
        Case "mins": Singular = "min"
        Case "secs": Singular = "s"
        Case "hrs": Singular = "h"
        Case "khzs": Singular = "kHz"
        Case "mhzs": Singular = "MHz"
        Case "ghzs": Singular = "GHz"
        Case "dbs": Singular = "dB"
    End Select
End Function

Private Function SpelledValue(ByVal w As String) As String
    Dim i As Long, a As Variant, v As Variant
    a = Split(SPELLED, "|")
    v = Array("1", "2", "3", "4", "5", "6", "7", "8", "9", "10", "11", "12", "15", "20", "50", "100")
    For i = 0 To UBound(a)
        If a(i) = LCase$(w) Then SpelledValue = v(i): Exit Function
    Next
End Function

Private Sub Units(ByVal sIdx As Long, ByVal base As Long, ByVal t As String, ByVal doSym As Boolean, ByVal doNum As Boolean, _
                  ByVal rateMinor As String)
    Dim m As Object, nb As String, tok As String, want As String, a As Long
    nb = ChrW(160)
    If doSym Then
        For Each m In Rx("(\d)([ " & nb & "]?)([A-Za-z]{2,4})\b(\.?)").Execute(t)
            tok = m.SubMatches(2)
            a = m.FirstIndex + 1 + Len(m.SubMatches(1))
            want = SymbolCase(LCase$(tok))
            ' 2 CM, 5 MM, 3 DB, 4 KM in capitals read as acronyms (configuration management, millions): left
            If Len(want) > 0 And UCase$(tok) = tok And InStr(CAPS_SYMBOLS, "|" & tok & "|") = 0 Then want = "": tok = ""
            If Len(tok) = 0 Then
            ElseIf Len(want) > 0 And tok <> want Then
                AddFix "unit_symbol", sIdx, base, t, a, Len(tok), want
            ElseIf Len(Singular(LCase$(tok))) > 0 Then
                AddFix "unit_symbol", sIdx, base, t, a, Len(tok), Singular(LCase$(tok))
            ElseIf m.SubMatches(3) = "." And Len(want) > 0 Then
                If Hits("^\s+[a-z]", Mid$(t, m.FirstIndex + Len(m.Value) + 1)) > 0 Then AddFix "unit_symbol", sIdx, base, t, a, Len(tok) + 1, tok
            End If
        Next
    End If
    If doNum Then
        For Each m In Rx("\b(" & SPELLED & ")([ " & nb & "])(kg|km|cm|mm|kHz|MHz|GHz|Hz|dB|kW|kV|ms|Mbps|Gbps|kbps|lb|%|percent)(?![\w])", True).Execute(t)
            AddFix "unit_numeral", sIdx, base, t, m.FirstIndex, Len(m.SubMatches(0)), SpelledValue(m.SubMatches(0))
        Next
    End If
    If Len(rateMinor) > 0 Then
        If rateMinor = "Mb/s" Then
            For Each m In Rx("(\d[ " & nb & "]?)([MGk])b/s\b").Execute(t)
                AddFix "data_rate", sIdx, base, t, m.FirstIndex + Len(m.SubMatches(0)), 4, m.SubMatches(1) & "bps"
            Next
        Else
            For Each m In Rx("(\d[ " & nb & "]?)([MGk])bps\b").Execute(t)
                AddFix "data_rate", sIdx, base, t, m.FirstIndex + Len(m.SubMatches(0)), 4, m.SubMatches(1) & "b/s"
            Next
        End If
    End If
End Sub

' 1.54.0 (M-UP): a unit's power written with ^ (in^3, s^-1): the ^ goes and the power is set superscript at Fix.
Private Sub UnitPowers(ByVal sIdx As Long, ByVal base As Long, ByVal t As String)
    Dim m As Object, a As Long, pw As String
    For Each m In Rx("(^|[^A-Za-z_^])(" & POWER_UNITS & ")\^([-" & ChrW(8722) & "]?\d+)(?![A-Za-z0-9_^]|\.\d)").Execute(t)
        a = m.FirstIndex + Len(m.SubMatches(0))
        pw = Replace(m.SubMatches(2), ChrW(8722), "-")
        AddFix "unit_power", sIdx, base, t, a, Len(m.SubMatches(1)) + 1 + Len(m.SubMatches(2)), m.SubMatches(1) & pw, _
               pw & " set superscript", Len(m.SubMatches(1))
    Next
End Sub

' The form to flag in this document (the one Rules does not allow, or with both allowed the one used less), "" for none.
Private Function Minor(ByVal forms As String, ByVal a As String, ByVal b As String, ByVal na As Long, ByVal nb As Long) As String
    If NForms(forms) <= 1 Then
        If InStr(forms, "|" & a & "|") > 0 Then
            If nb > 0 Then Minor = b
        Else
            If na > 0 Then Minor = a
        End If
    ElseIf na > 0 And nb > 0 Then
        Minor = IIf(na >= nb, b, a)
    End If
End Function

' Reads the body, footnotes and endnotes of d, or of the document in front. Returns a line for the window.
Public Function SKW_TfScan(Optional ByVal d As Object = Nothing) As String
    Dim st As Object, p As Object, t As String, sIdx As Long, txt As String, usMinor As String, rateMinor As String
    Dim dashWay As String, prefWay As String, doPow As Boolean
    Dim doDash As Boolean, doFrom As Boolean, doRange As Boolean, doEg As Boolean, doQuote As Boolean, doPref As Boolean, quoteWay As String
    Dim doLy As Boolean, doComp As Boolean, doSym As Boolean, doNum As Boolean, base As Long
    If d Is Nothing Then
        If Documents.Count = 0 Then SKW_TfScan = "Open a document first.": Exit Function
        Set d = ActiveDocument
    End If
    Set mDoc = d
    Set mItems = New Collection
    Set mStories = New Collection
    Set mClaimed = CreateObject("Scripting.Dictionary")
    ReadKept
    dashWay = SKW_TeRuleValue("dash_break", "Closed em dash")
    prefWay = SKW_TeRuleValue("prefix_closed", "Closed")
    doPow = SKW_TeRuleOn("unit_power")
    ' read once: each asks the effort's data
    doDash = SKW_TeRuleOn("dash_break"): doFrom = SKW_TeRuleOn("range_from"): doRange = SKW_TeRuleOn("range_dash")
    doEg = SKW_TeRuleOn("eg_comma"): doQuote = SKW_TeRuleOn("quote_punct"): doPref = SKW_TeRuleOn("prefix_closed")
    doLy = SKW_TeRuleOn("ly_hyphen"): doComp = SKW_TeRuleOn("compound_mod")
    doSym = SKW_TeRuleOn("unit_symbol"): doNum = SKW_TeRuleOn("unit_numeral")
    If SKW_TeRuleOn("quotes") Then quoteWay = SKW_TeRuleValue("quotes", "Smart")
    SKW_TeStart mDoc
    txt = mDoc.Content.Text
    If SKW_TeRuleOn("us_form") Then
        usMinor = Minor(SKW_TeForms(SKW_TeRuleValue("us_form", "US")), "US", "U.S.", Hits("(^|[^\w.])US(?![\w.])", txt), _
                        Hits("\bU\.\s?S\.(?!\s?A\b)", txt))
    End If
    If SKW_TeRuleOn("data_rate") Then
        rateMinor = Minor(SKW_TeForms(SKW_TeRuleValue("data_rate", "Mbps")), "Mbps", "Mb/s", Hits("\d[ " & ChrW(160) & "]?[MGk]bps\b", txt), _
                          Hits("\d[ " & ChrW(160) & "]?[MGk]b/s\b", txt))
    End If
    Application.ScreenUpdating = False
    For Each st In SKW_Stories(mDoc)
        If st.StoryType = wdMainTextStory Or st.StoryType = wdFootnotesStory Or st.StoryType = wdEndnotesStory Then
            mStories.Add st
            sIdx = mStories.Count
            For Each p In st.Paragraphs
                t = SKW_TeParaText(p)
                If Len(t) > 1 Then
                    base = p.Range.Start
                    If doPow And InStr(t, "^") > 0 Then
                        If Not SKW_TeIsToc(p) Then UnitPowers sIdx, base, t
                    End If
                    If Not IsSkipped(p) Then
                        If doDash Then Dashes sIdx, base, t, dashWay
                        Ranges sIdx, base, t, doFrom, doRange
                        Punct sIdx, base, t, usMinor, doEg, doQuote, quoteWay
                        If doPref Then ClosePrefixes sIdx, base, t, prefWay
                        HyphenCompounds sIdx, base, t, doLy, doComp
                        Units sIdx, base, t, doSym, doNum, rateMinor
                    End If
                End If
            Next
        End If
    Next
    Application.ScreenUpdating = True
    SKW_TfScan = mItems.Count & " place(s) to fix in dashes, numbers, hyphens and units."
End Function

' ---------------------------------------------------------------------
' The list, as Keep Together's (the window reads these)
' ---------------------------------------------------------------------
' Every place the last scan found (1.59.0), for the Technical Edit window: SKW_TfScan's own Dictionaries.
Public Function SKW_TfAll() As Collection
    If mItems Is Nothing Then Set mItems = New Collection
    Set SKW_TfAll = mItems
End Function

Private Function GroupCount(ByVal grp As String) As Long
    Dim x As Object
    If mItems Is Nothing Then Exit Function
    For Each x In mItems
        If x("grp") = grp Then GroupCount = GroupCount + 1
    Next
End Function

' The groups the scan found, in order: one "grp|caption|count|state" line each (state: 0 none, 1 some, 2 all ticked).
Public Function SKW_TfGroups() As String
    Dim g As Variant, s As String, n As Long
    For Each g In Split(GROUPS, "|")
        n = GroupCount(CStr(g))
        If n > 0 Then s = s & IIf(Len(s) > 0, vbLf, "") & g & "|" & SKW_TfGroupName(CStr(g)) & " (" & n & ")|" & n & "|" & SKW_TfGroupState(CStr(g))
    Next
    SKW_TfGroups = s
End Function

Public Function SKW_TfGroupState(ByVal grp As String) As Long
    Dim x As Object, n As Long, t As Long
    If mItems Is Nothing Then Exit Function
    For Each x In mItems
        If x("grp") = grp Then
            n = n + 1
            If x("ticked") Then t = t + 1
        End If
    Next
    If t = 0 Then
        SKW_TfGroupState = 0
    ElseIf t = n Then
        SKW_TfGroupState = 2
    Else
        SKW_TfGroupState = 1
    End If
End Function

Private Function PageOf(ByVal x As Object) As String
    Dim r As Object
    If Len(x("page")) = 0 Then
        On Error Resume Next
        Set r = mStories(x("story")).Duplicate
        r.SetRange x("at"), x("at")
        x("page") = SKW_Page(r)
        If Len(x("page")) = 0 Then x("page") = "?"
    End If
    PageOf = x("page")
End Function

' A group's places: one line each, "key|text|page|words and fix|ticked". The page is read when the group is opened.
Public Function SKW_TfItems(ByVal grp As String) As String
    Dim x As Object, s As String
    If mItems Is Nothing Then Exit Function
    For Each x In mItems
        If x("grp") = grp Then
            s = s & IIf(Len(s) > 0, vbLf, "") & x("key") & "|" & Replace(x("text"), "|", "/") & "|" & PageOf(x) & "|" & Replace(x("words"), "|", "/") & "|" & IIf(x("ticked"), "1", "0")
        End If
    Next
    SKW_TfItems = s
End Function

Public Sub SKW_TfTick(ByVal key As String, ByVal onOff As Boolean)
    Dim x As Object
    If mItems Is Nothing Then Exit Sub
    For Each x In mItems
        If x("key") = key Then x("ticked") = onOff
    Next
End Sub

Public Sub SKW_TfTickGroup(ByVal grp As String, ByVal onOff As Boolean)
    Dim x As Object
    If mItems Is Nothing Then Exit Sub
    For Each x In mItems
        If x("grp") = grp Then x("ticked") = onOff
    Next
End Sub

Public Sub SKW_TfTickAll(ByVal onOff As Boolean)
    Dim x As Object
    If mItems Is Nothing Then Exit Sub
    For Each x In mItems
        x("ticked") = onOff
    Next
End Sub

Public Function SKW_TfTickedCount() As Long
    Dim x As Object
    If mItems Is Nothing Then Exit Function
    For Each x In mItems
        If x("ticked") Then SKW_TfTickedCount = SKW_TfTickedCount + 1
    Next
End Function

Private Function ItemOf(ByVal key As String) As Object
    Dim x As Object
    If mItems Is Nothing Then Exit Function
    For Each x In mItems
        If x("key") = key Then Set ItemOf = x: Exit Function
    Next
End Function

Public Function SKW_TfShow(ByVal key As String) As String
    Dim x As Object, r As Object
    Set x = ItemOf(key)
    If x Is Nothing Then SKW_TfShow = "Pick a row first.": Exit Function
    On Error GoTo Fail
    mDoc.Activate
    Set r = mStories(x("story")).Duplicate
    r.SetRange x("at"), x("at") + Len(x("raw"))
    r.Select
    SKW_TfShow = "Shown: " & x("text") & " (page " & PageOf(x) & ")."
    Exit Function
Fail:
    SKW_TfShow = "Word could not go to it (" & Err.Description & "). If the document changed, close this window and open it again."
End Function

' ---------------------------------------------------------------------
' Fix: the ticked changes, as plain edits in one Undo step.
' ---------------------------------------------------------------------
Private Function Sig() As String
    Dim x As Object, s As String
    For Each x In mItems
        s = s & x("grp") & ":" & x("story") & ":" & x("at") & ":" & x("raw") & ";"
    Next
    Sig = s
End Function

' "Join" is the window's name for its main button's work (the window is built as Keep Together's).
Public Function SKW_TfJoin() As String
    Dim before As String, keep As Object, x As Object, arr() As String, i As Long, r As Object, n As Long, msg As String
    Dim track As Boolean, per As Object, g As Variant, done As String, byKey As Object, k As String
    If mItems Is Nothing Or mDoc Is Nothing Then SKW_TfJoin = "Nothing is listed yet.": Exit Function
    If SKW_TfTickedCount() = 0 Then SKW_TfJoin = "Tick what to fix first.": Exit Function
    On Error Resume Next
    mDoc.Activate
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        SKW_TfJoin = "The document this list was made for is closed. Close this window and open it again."
        Exit Function
    End If
    On Error GoTo 0
    Set keep = CreateObject("Scripting.Dictionary")
    For Each x In mItems
        If x("ticked") Then keep(x("grp") & ":" & x("story") & ":" & x("at") & ":" & x("raw")) = 1
    Next
    before = Sig()
    SKW_TfScan
    If Sig() <> before Then
        SKW_TfJoin = "The document changed since the list was made, so it is made again and nothing was fixed. Tick and press Fix again."
        Exit Function
    End If
    Set per = CreateObject("Scripting.Dictionary")
    Set byKey = CreateObject("Scripting.Dictionary")
    ReDim arr(1 To keep.Count)
    For Each x In mItems
        k = x("grp") & ":" & x("story") & ":" & x("at") & ":" & x("raw")
        If keep.Exists(k) Then
            x("ticked") = True
            i = i + 1
            arr(i) = Format$(x("story"), "000") & Format$(x("at"), "0000000000") & "|" & x("key")
            Set byKey(x("key")) = x
        End If
    Next
    If i = 0 Then SKW_TfJoin = "Nothing ticked is left to fix.": Exit Function
    ReDim Preserve arr(1 To i)
    QSortDown arr, 1, UBound(arr)
    msg = SKW_Begin("Fix dashes and numbers", True)
    If Len(msg) > 0 Then SKW_TfJoin = msg: Exit Function
    track = mDoc.TrackRevisions
    On Error GoTo Fail
    mDoc.TrackRevisions = False
    For i = 1 To UBound(arr)
        Set x = byKey(Split(arr(i), "|")(1))
        Set r = mStories(x("story")).Duplicate
        r.SetRange x("at"), x("at") + Len(x("raw"))
        If r.Text = x("raw") Then
            r.Text = x("fix")
            If x("sup") >= 0 Then           ' 1.54.0: the power after the unit is set superscript
                r.SetRange x("at") + x("sup"), x("at") + Len(x("fix"))
                r.Font.Superscript = True
            End If
            n = n + 1
            per(x("grp")) = per(x("grp")) + 1
        End If
    Next
    mDoc.TrackRevisions = track
    SKW_Finish
    For Each g In Split(GROUPS, "|")
        If per.Exists(CStr(g)) Then done = done & IIf(Len(done) > 0, ", ", "") & SKW_TfGroupName(CStr(g)) & " " & per(CStr(g))
    Next
    SKW_TfJoin = "Fixed " & n & " place(s): " & done & ", as plain edits. One Ctrl+Z puts them back."
    SKW_TfScan
    Exit Function
Fail:
    msg = Err.Description
    On Error Resume Next
    mDoc.TrackRevisions = track
    SKW_Finish
    SKW_TfScan
    SKW_TfJoin = "Word stopped the fix (" & msg & "). One Ctrl+Z puts back what was done."
End Function

' Largest first (story, then position).
Private Sub QSortDown(arr() As String, ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long, piv As String, tmp As String
    If lo >= hi Then Exit Sub
    i = lo: j = hi
    piv = arr((lo + hi) \ 2)
    Do While i <= j
        Do While arr(i) > piv: i = i + 1: Loop
        Do While arr(j) < piv: j = j - 1: Loop
        If i <= j Then
            tmp = arr(i): arr(i) = arr(j): arr(j) = tmp
            i = i + 1: j = j - 1
        End If
    Loop
    If lo < j Then QSortDown arr, lo, j
    If i < hi Then QSortDown arr, i, hi
End Sub

' ---------------------------------------------------------------------
' The tool
' ---------------------------------------------------------------------

' Lists, in groups, what Chicago and the rules in use fix in dashes, number ranges, e.g. and quotation marks, US or U.S., prefixes, -ly words and compounds, unit symbols, numbers before units, data rates and unit powers (in^3 to a raised 3), each group opening to its places with Show. Tick and press Fix: the changes are plain edits, and one Ctrl+Z puts them back.
Public Sub FixDashesAndNumbers()
    If Documents.Count = 0 Then SKW_Say "Open a document first.": Exit Sub
    If SKW_IsQuiet() Then Exit Sub
    SKW_TfScan
    frmSKWTeFix.Show vbModeless
End Sub
