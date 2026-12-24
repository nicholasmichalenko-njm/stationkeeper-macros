Attribute VB_Name = "SKW_FontSpace"
' =====================================================================
' Stationkeeper Tools: Change Fonts and Spacing (1.60.0, WM-1 of "His own macros, sorted" on
' claude/stationkeeper-technical-editing-direction.md; his card of 2026-12-23 21:20 MT, "Build all ten, in order").
'   ChangeFontsAndSpacing  opens a window beside the document. Pick what to change: styles, table styles, the text in every
'                          table, or the selection. Tick the font, the size or the line spacing to set; each box is filled
'                          with the effort's or the Global value and says which, and can be changed for this document only
'                          (SKW_Values). It says how many will change before anything does. One Undo puts a change back.
' Only what is ticked changes. A style that is based on a changed one, and is not ticked itself, keeps the look it had.
' Symbol fonts keep their font. Captions inside a table are left alone. Words are never changed, and no list is written.
' The window (frmSKWFontSpace) calls the functions here; the tests call them too.
' =====================================================================
Option Explicit

Private Const MIXED As Long = 9999999
Private Const NEAR As Double = 0.03
Private Const PROPS As String = "font|size|lines"

Private mDoc As Object
Private mWhat As String            ' styles, tstyles, tables, sel
Private mRows As Collection        ' the styles listed: Dictionary name, font, size, lines, used, ticked
Private mOn As Object              ' prop -> True when it is ticked to be set
Private mVal As Object             ' prop -> what its box holds
Private mOwn As Object             ' prop -> True when the person changed the box
Private mHand As Boolean           ' also the text formatted by hand in the ticked styles
Private mCount As Long             ' how many the window says will change
Private mHandCount As Long
Private mA As Long, mB As Long, mStory As Long     ' the selection that was counted

' ---------------------------------------------------------------------
' Opening and the lists
' ---------------------------------------------------------------------
Public Function SKW_FsOpen() As String
    Dim p As Variant
    If Documents.Count = 0 Then SKW_FsOpen = "Open a document first.": Exit Function
    Set mDoc = ActiveDocument
    If mDoc.ProtectionType <> wdNoProtection Then
        SKW_FsOpen = "This document is protected, so its formatting cannot be changed. Take the protection off (Review, Restrict Editing) and try again."
        Exit Function
    End If
    Set mOn = CreateObject("Scripting.Dictionary")
    Set mVal = CreateObject("Scripting.Dictionary")
    Set mOwn = CreateObject("Scripting.Dictionary")
    For Each p In Split(PROPS, "|")
        mOn(p) = False: mVal(p) = "": mOwn(p) = False
    Next
    mHand = False
    Set mRows = Nothing                 ' nothing is ticked when the window opens
    SKW_FsWhat "styles"
End Function

Private Function StillOpen() As Boolean
    Dim s As String
    On Error Resume Next
    s = mDoc.FullName
    If Err.Number = 0 Then mDoc.Activate
    StillOpen = (Err.Number = 0)
End Function

Public Sub SKW_FsWhat(ByVal w As String)
    mWhat = w
    If Not StillOpen() Then Exit Sub
    ReadRows
    SKW_FsFill
    SKW_FsCount
End Sub

Public Function SKW_FsWhatNow() As String
    SKW_FsWhatNow = mWhat
End Function

' Style names are read afresh; ticks are kept by name.
Private Sub ReadRows()
    Dim keep As Object, x As Object, st As Object, used As Object, nm As Variant, late As New Collection, saved As Boolean
    Set keep = CreateObject("Scripting.Dictionary")
    If Not mRows Is Nothing Then
        For Each x In mRows
            If x("ticked") Then keep(LCase$(x("name")) & "|" & x("table")) = 1
        Next
    End If
    Set mRows = New Collection
    If mWhat <> "styles" And mWhat <> "tstyles" Then Exit Sub
    saved = mDoc.Saved
    Set used = CreateObject("Scripting.Dictionary")
    If mWhat = "styles" Then
        For Each nm In SKW_RemapStyleNames(True)
            used(LCase$(nm)) = 1
            Set st = SKW_GetStyle(mDoc, CStr(nm))
            If Not st Is Nothing Then mRows.Add RowOf(st, True, False)
        Next
        For Each nm In SKW_RemapStyleNames(False)
            If Not used.Exists(LCase$(nm)) Then
                Set st = SKW_GetStyle(mDoc, CStr(nm))
                If Not st Is Nothing Then mRows.Add RowOf(st, False, False)
            End If
        Next
    Else
        Dim t As Object
        On Error Resume Next
        For Each t In mDoc.Tables
            nm = "": nm = t.Style.NameLocal
            If Len(nm) > 0 Then used(LCase$(nm)) = 1
        Next
        For Each st In mDoc.Styles
            If st.Type = wdStyleTypeTable Then
                If used.Exists(LCase$(st.NameLocal)) Then
                    mRows.Add RowOf(st, True, True)
                ElseIf st.InUse And Not st.BuiltIn Then
                    late.Add RowOf(st, False, True)
                End If
            End If
        Next
        On Error GoTo 0
        For Each x In late
            mRows.Add x
        Next
    End If
    For Each x In mRows
        x("ticked") = keep.Exists(LCase$(x("name")) & "|" & x("table"))
    Next
    If saved And Not mDoc.Saved Then mDoc.Saved = True
End Sub

Private Function RowOf(ByVal st As Object, ByVal used As Boolean, ByVal isTable As Boolean) As Object
    Dim x As Object
    Set x = CreateObject("Scripting.Dictionary")
    x("name") = st.NameLocal
    x("used") = used
    x("table") = isTable
    x("ticked") = False
    x("now") = Now3(st, st.ParagraphFormat)
    Set RowOf = x
End Function

' "Arial, 11 pt, Single" for a style.
Private Function Now3(ByVal o As Object, ByVal pf As Object) As String
    Dim s As String, k As String
    s = SKW_StyleFont(mDoc, o)
    k = ""
    On Error Resume Next
    If o.Font.Size > 0 And o.Font.Size < 1639 Then k = SKW_ValNum(o.Font.Size) & " pt"
    If Len(k) > 0 Then s = s & IIf(Len(s) > 0, ", ", "") & k
    k = ""
    k = SKW_LinesOf(pf)
    If Len(k) > 0 Then s = s & IIf(Len(s) > 0, ", ", "") & k
    Now3 = s
End Function

' One line each: "3|Body Text|Arial, 11 pt, Single|used|1".
Public Function SKW_FsRows() As String
    Dim x As Object, i As Long, s As String
    For Each x In mRows
        i = i + 1
        s = s & IIf(i > 1, vbLf, "") & i & "|" & Replace(x("name"), "|", "/") & "|" & Replace(x("now"), "|", "/") & "|" & _
            IIf(x("used"), "used", "not used") & "|" & IIf(x("ticked"), "1", "0")
    Next
    SKW_FsRows = s
End Function

Public Sub SKW_FsTick(ByVal i As Long, ByVal yes As Boolean)
    If i < 1 Or i > mRows.Count Then Exit Sub
    mRows(i)("ticked") = yes
End Sub

' Every style, or none when all are ticked already.
Public Function SKW_FsTickAll()        ' a function, so Word and the menu do not list it as a macro
    Dim x As Object, all As Boolean
    all = True
    For Each x In mRows
        If Not x("ticked") Then all = False
    Next
    For Each x In mRows
        x("ticked") = Not all
    Next
End Function

Private Function TickedRows() As Long
    Dim x As Object
    For Each x In mRows
        If x("ticked") Then TickedRows = TickedRows + 1
    Next
End Function

' ---------------------------------------------------------------------
' The three boxes
' ---------------------------------------------------------------------
' The value to fill in: the ticked styles' own when they share one, else the body text's (or the table text's).
Private Function Filled(ByVal prop As String) As String
    Dim x As Object, v As String, first As String, n As Long
    If mWhat = "styles" Then
        For Each x In mRows
            If x("ticked") Then
                v = SKW_ValFor(prop, x("name"))
                n = n + 1
                If n = 1 Then first = v
                If v <> first Then first = ""
            End If
        Next
        If Len(first) > 0 Then Filled = first: Exit Function
        Filled = SKW_ValFor(prop, SKW_BODY)
    ElseIf mWhat = "sel" Then
        If SelInTable() Then Filled = SKW_ValFor(prop, SKW_TABLE) Else Filled = SKW_ValFor(prop, SKW_BODY)
    Else
        Filled = SKW_ValFor(prop, SKW_TABLE)
    End If
End Function

Private Function SelInTable() As Boolean
    On Error Resume Next
    SelInTable = mDoc.ActiveWindow.Selection.Information(wdWithInTable)
End Function

' Fills the boxes the person has not changed.
Public Function SKW_FsFill()        ' a function, so Word and the menu do not list it as a macro
    Dim p As Variant, v As String
    For Each p In Split(PROPS, "|")
        If Not mOwn(p) Then
            v = Filled(CStr(p))
            If Len(v) > 0 Then mVal(p) = Split(v, "|")(0) Else mVal(p) = ""
        End If
    Next
End Function

Public Function SKW_FsBox(ByVal prop As String) As String
    SKW_FsBox = mVal(prop)
End Function

Public Function SKW_FsOn(ByVal prop As String) As Boolean
    SKW_FsOn = mOn(prop)
End Function

Public Function SKW_FsSays(ByVal prop As String) As String
    SKW_FsSays = SKW_ValSay(Filled(prop), mVal(prop))
End Function

Public Sub SKW_FsSetOn(ByVal prop As String, ByVal yes As Boolean)
    mOn(prop) = yes
End Sub

' The person picked or typed a value. The filled value typed again is the filled value.
Public Sub SKW_FsSetBox(ByVal prop As String, ByVal v As String)
    Dim f As String
    v = Trim$(v)
    f = Filled(prop)
    If Len(f) > 0 Then f = Split(f, "|")(0)
    mOwn(prop) = (StrComp(v, f, vbTextCompare) <> 0)
    mVal(prop) = v
End Sub

Public Sub SKW_FsSetHand(ByVal yes As Boolean)
    mHand = yes
End Sub

' "" when the boxes that are ticked can be used, else what to put right.
Public Function SKW_FsWrong() As String
    Dim v As Double, rule As Long
    If Not (mOn("font") Or mOn("size") Or mOn("lines")) Then SKW_FsWrong = "Tick Font, Size or Line spacing to say what to set.": Exit Function
    If mOn("font") And Len(mVal("font")) = 0 Then SKW_FsWrong = "Pick a font.": Exit Function
    If mOn("size") Then
        If Not SKW_ValRead(mVal("size"), v) Then SKW_FsWrong = "Type the size in points, such as 11.": Exit Function
        If v < 1 Or v > 400 Or Abs(v * 2 - Int(v * 2 + 0.001)) > 0.01 Then SKW_FsWrong = "Word takes sizes from 1 to 400 points, in half points.": Exit Function
    End If
    If mOn("lines") Then
        If Not SKW_LinesRead(mVal("lines"), rule, v) Then SKW_FsWrong = "Type the line spacing as Single, 1.15, 1.5, Double, Exactly 12 pt or At least 12 pt.": Exit Function
    End If
    If (mWhat = "styles" Or mWhat = "tstyles") Then
        If TickedRows() = 0 Then SKW_FsWrong = "Tick the styles to change."
    ElseIf mWhat = "sel" Then
        If Not HasSel() Then SKW_FsWrong = "Select the text to change in the document, then press Count Again."
    ElseIf mDoc.Tables.Count = 0 Then
        SKW_FsWrong = "This document has no tables."
    End If
End Function

' Worth knowing before pressing Change: the font is not on the list or not on this PC, or a value is under what the RFP allows.
Public Function SKW_FsNote() As String
    Dim s As String, f As Variant, ok As Boolean, n As Long, v As Double, least As Double, rule As Long, part As String
    If mOn("font") And Len(mVal("font")) > 0 Then
        For Each f In SKW_ValAllowed()
            n = n + 1
            If StrComp(f, mVal("font"), vbTextCompare) = 0 Then ok = True
        Next
        If n > 0 And Not ok Then s = mVal("font") & " is not on the Fonts allowed list. "
        ok = False
        For Each f In SKW_ValFonts()
            If StrComp(f, mVal("font"), vbTextCompare) = 0 Then ok = True: Exit For
        Next
        If Not ok Then s = s & "This PC does not have a font named " & mVal("font") & ". "
    End If
    part = IIf(mWhat = "tables" Or mWhat = "tstyles", "table", "body")
    If mOn("size") Then
        least = SKW_ValLeast(part & " size")
        If SKW_ValRead(mVal("size"), v) And least > 0 And v < least - NEAR Then s = s & "The RFP asks for " & SKW_ValNum(least) & " pt or larger " & IIf(part = "table", "in tables", "body text") & ". "
    End If
    If mOn("lines") And part = "body" Then
        least = SKW_ValLeast("body lines")
        If least > 0 And SKW_LinesRead(mVal("lines"), rule, v) Then
            If rule <> wdLineSpaceExactly And rule <> wdLineSpaceAtLeast And v / 12 < least - NEAR Then s = s & "The RFP asks for line spacing of " & SKW_ValNum(least) & " or more. "
        End If
    End If
    If mOn("font") Or mOn("size") Or mOn("lines") Then s = SKW_ValOtherTemplate(mDoc) & s
    If mWhat = "tstyles" Then s = s & "Text whose own paragraph style sets a font, a size or a spacing keeps it."
    SKW_FsNote = Trim$(s)
End Function

' ---------------------------------------------------------------------
' Counting what will change
' ---------------------------------------------------------------------
Private Function HasSel() As Boolean
    Dim s As Object
    On Error Resume Next
    Set s = mDoc.ActiveWindow.Selection
    HasSel = (s.End > s.Start)
End Function

Private Function IsSymbolFont(ByVal nm As String) As Boolean
    Select Case LCase$(nm)
        Case "symbol", "wingdings", "wingdings 2", "wingdings 3", "webdings", "mt extra", "cambria math", "segoe ui symbol", "segoe ui emoji": IsSymbolFont = True
    End Select
End Function

' Is it all in this font, leaving out what is in a symbol font? Text in several fonts is read piece by piece.
Private Function InFont(ByVal o As Object, ByVal want As String) As Boolean
    Dim nm As String, w As Object, c As Object
    nm = o.Font.Name
    If Left$(nm, 1) = "+" Then nm = SKW_StyleFont(mDoc, o)
    If Len(nm) > 0 Then InFont = (StrComp(nm, want, vbTextCompare) = 0 Or IsSymbolFont(nm)): Exit Function
    For Each w In o.Words
        nm = w.Font.Name
        If Len(nm) = 0 Then
            For Each c In w.Characters
                nm = c.Font.Name
                If StrComp(nm, want, vbTextCompare) <> 0 And Not IsSymbolFont(nm) Then Exit Function
            Next
        ElseIf StrComp(nm, want, vbTextCompare) <> 0 And Not IsSymbolFont(nm) Then
            Exit Function
        End If
    Next
    InFont = True
End Function

' Does a style or a stretch of text already have every ticked value? What is mixed does not.
Private Function Has(ByVal o As Object, ByVal pf As Object) As Boolean
    Dim v As Double, rule As Long
    If mOn("font") Then
        If Not InFont(o, mVal("font")) Then Exit Function
    End If
    If mOn("size") Then
        SKW_ValRead mVal("size"), v
        If Abs(o.Font.Size - v) > NEAR Then Exit Function
    End If
    If mOn("lines") Then
        SKW_LinesRead mVal("lines"), rule, v
        If SKW_LinesOf(pf) <> SKW_LinesSay(rule, v) Then Exit Function
    End If
    Has = True
End Function

Private Function RowEnd(ByVal q As Object) As Boolean
    On Error Resume Next
    If q.End - q.Start = 1 Then
        If q.Text = vbCr & Chr$(7) Then RowEnd = q.Information(wdAtEndOfRowMarker)
    End If
End Function

' The paragraphs of a range that lack a ticked value. In a table, captions are left out.
Private Function Lacking(ByVal r As Object, ByVal noCaptions As Boolean) As Collection
    Dim c As New Collection, p As Object, q As Object, cap As String
    cap = SKW_Setting("CaptionStyle", "Caption")
    For Each p In r.Paragraphs
        SKW_Pulse
        Set q = p.Range.Duplicate
        If mWhat = "sel" Then
            If q.Start < r.Start Then q.Start = r.Start
            If q.End > r.End Then q.End = r.End
        End If
        If RowEnd(q) Then
            ' the mark that ends a table's row holds no text
        ElseIf Not Has(q, q.ParagraphFormat) Then
            If noCaptions Then
                If StrComp(SKW_ParaStyleName(q), cap, vbTextCompare) <> 0 Then c.Add q
            Else
                c.Add q
            End If
        End If
    Next
    Set Lacking = c
End Function

' The paragraphs in the ticked styles that do not look as their style does, in what is ticked to be set.
Private Function ByHand() As Collection
    Dim c As New Collection, x As Object, was As Object, story As Object, p As Object, nm As String, st As Object, q As Object
    Set was = CreateObject("Scripting.Dictionary")
    For Each x In mRows
        If x("ticked") Then
            Set st = SKW_GetStyle(mDoc, x("name"))
            If Not st Is Nothing Then was(LCase$(x("name"))) = Array(SKW_StyleFont(mDoc, st), CDbl(st.Font.Size), SKW_LinesOf(st.ParagraphFormat))
        End If
    Next
    For Each story In SKW_Stories(mDoc)
        If story.StoryType <> wdCommentsStory Then
            For Each p In story.Paragraphs
                SKW_Pulse
                nm = LCase$(SKW_ParaStyleName(p.Range))
                If was.Exists(nm) Then
                    Set q = p.Range
                    If Differs(q, was(nm)) Then
                        If Not Has(q, q.ParagraphFormat) Then c.Add q.Duplicate
                    End If
                End If
            Next
        End If
    Next
    Set ByHand = c
End Function

Private Function Differs(ByVal q As Object, ByVal look As Variant) As Boolean
    If mOn("font") Then
        If Not InFont(q, look(0)) Then Differs = True: Exit Function
    End If
    If mOn("size") Then
        If Abs(q.Font.Size - look(1)) > NEAR Then Differs = True: Exit Function
    End If
    If mOn("lines") Then Differs = (SKW_LinesOf(q.ParagraphFormat) <> look(2))
End Function

Private Function StylesLacking() As Collection
    Dim c As New Collection, x As Object, st As Object
    For Each x In mRows
        If x("ticked") Then
            Set st = SKW_GetStyle(mDoc, x("name"))
            If Not st Is Nothing Then
                If Not Has(st, st.ParagraphFormat) Then c.Add st
            End If
        End If
    Next
    Set StylesLacking = c
End Function

Private Function TablesLacking() As Collection
    Dim c As New Collection, t As Object, q As Object
    For Each t In mDoc.Tables
        For Each q In Lacking(t.Range, True)
            c.Add q
        Next
    Next
    Set TablesLacking = c
End Function

' Counts again; SKW_FsHead tells it.
Public Function SKW_FsCount()        ' a function, so Word and the menu do not list it as a macro
    Dim s As Object
    mCount = 0: mHandCount = 0: mA = -1
    If Len(SKW_FsWrong()) > 0 Then Exit Function
    Select Case mWhat
        Case "styles", "tstyles"
            mCount = StylesLacking().Count
            If mHand And mWhat = "styles" Then mHandCount = ByHand().Count
        Case "tables": mCount = TablesLacking().Count
        Case "sel"
            Set s = mDoc.ActiveWindow.Selection
            mA = s.Start: mB = s.End: mStory = s.StoryType
            mCount = Lacking(s.Range, False).Count
    End Select
End Function

Public Function SKW_FsWill() As Long
    SKW_FsWill = mCount + mHandCount
End Function

Private Function Many(ByVal n As Long, ByVal one As String, ByVal more As String) As String
    Many = Format$(n, "#,##0") & " " & IIf(n = 1, one, more)
End Function

Private Function Thing(ByVal n As Long) As String
    Select Case mWhat
        Case "styles": Thing = Many(n, "style", "styles")
        Case "tstyles": Thing = Many(n, "table style", "table styles")
        Case "tables": Thing = Many(n, "paragraph in tables", "paragraphs in tables")
        Case Else: Thing = Many(n, "selected paragraph", "selected paragraphs")
    End Select
End Function

' What pressing Change will do, in one line.
Public Function SKW_FsHead() As String
    Dim w As String
    w = SKW_FsWrong()
    If Len(w) > 0 Then SKW_FsHead = w: Exit Function
    If SKW_FsWill() = 0 Then SKW_FsHead = "Nothing to change: everything picked already has these values.": Exit Function
    If mCount > 0 Then SKW_FsHead = Thing(mCount)
    If mHandCount > 0 Then SKW_FsHead = SKW_FsHead & IIf(mCount > 0, " and ", "") & Many(mHandCount, "paragraph", "paragraphs") & " formatted by hand"
    SKW_FsHead = SKW_FsHead & " will change to " & Goal() & "."
End Function

Private Function Goal() As String
    Dim s As String, rule As Long, v As Double
    If mOn("font") Then s = mVal("font")
    If mOn("size") Then
        SKW_ValRead mVal("size"), v
        s = s & IIf(Len(s) > 0, ", ", "") & SKW_ValNum(v) & " pt"
    End If
    If mOn("lines") Then
        SKW_LinesRead mVal("lines"), rule, v
        s = s & IIf(Len(s) > 0, ", ", "") & "line spacing " & LCase$(SKW_LinesSay(rule, v))
    End If
    Goal = s
End Function

' ---------------------------------------------------------------------
' Changing
' ---------------------------------------------------------------------
Private Sub SetFont(ByVal r As Object, ByVal nm As String)
    Dim w As Object, c As Object, h As String
    h = r.Font.Name
    If Len(h) > 0 Then
        If Not IsSymbolFont(h) And StrComp(h, nm, vbTextCompare) <> 0 Then r.Font.Name = nm
        Exit Sub
    End If
    For Each w In r.Words
        SKW_Pulse
        h = w.Font.Name
        If Len(h) = 0 Then
            For Each c In w.Characters
                If Not IsSymbolFont(c.Font.Name) Then c.Font.Name = nm
            Next
        ElseIf Not IsSymbolFont(h) And StrComp(h, nm, vbTextCompare) <> 0 Then
            w.Font.Name = nm
        End If
    Next
End Sub

Private Sub SetText(ByVal r As Object)
    Dim v As Double, rule As Long
    If mOn("font") Then SetFont r, mVal("font")
    If mOn("size") Then SKW_ValRead mVal("size"), v: r.Font.Size = v
    If mOn("lines") Then SKW_LinesRead mVal("lines"), rule, v: SKW_LinesSet r.ParagraphFormat, rule, v
End Sub

Private Sub SetStyle(ByVal st As Object)
    Dim v As Double, rule As Long
    If mOn("font") Then If Not IsSymbolFont(st.Font.Name) Then st.Font.Name = mVal("font")
    If mOn("size") Then SKW_ValRead mVal("size"), v: st.Font.Size = v
    If mOn("lines") Then SKW_LinesRead mVal("lines"), rule, v: SKW_LinesSet st.ParagraphFormat, rule, v
End Sub

' What every style of the kind looks like now, so one that is only based on a changed style can be given its look back.
Private Function Looks() As Object
    Dim d As Object, st As Object
    Set d = CreateObject("Scripting.Dictionary")
    On Error Resume Next
    For Each st In mDoc.Styles
        If st.InUse Then
            If (mWhat = "styles" And (st.Type = wdStyleTypeParagraph Or st.Type = 6)) Or (mWhat = "tstyles" And st.Type = wdStyleTypeTable) Then
                d(st.NameLocal) = Array(st.Font.Name, CDbl(st.Font.Size), CLng(st.ParagraphFormat.LineSpacingRule), CDbl(st.ParagraphFormat.LineSpacing))
            End If
        End If
    Next
    Set Looks = d
End Function

Private Sub KeepOthers(ByVal was As Object)
    Dim k As Variant, x As Object, mine As Object, st As Object, a As Variant
    Set mine = CreateObject("Scripting.Dictionary")
    For Each x In mRows
        If x("ticked") Then mine(LCase$(x("name"))) = 1
    Next
    For Each k In was.Keys
        If Not mine.Exists(LCase$(k)) Then
            Set st = SKW_GetStyle(mDoc, CStr(k))
            a = was(k)
            If Not st Is Nothing Then
                If mOn("font") And Len(a(0)) > 0 Then If st.Font.Name <> a(0) Then st.Font.Name = a(0)
                If mOn("size") And a(1) > 0 And a(1) < 1639 Then If Abs(st.Font.Size - a(1)) > NEAR Then st.Font.Size = a(1)
                If mOn("lines") And a(2) <> MIXED Then
                    If SKW_LinesOf(st.ParagraphFormat) <> SKW_LinesSay(a(2), a(3)) Then SKW_LinesSet st.ParagraphFormat, a(2), a(3)
                End If
            End If
        End If
    Next
End Sub

Public Function SKW_FsChange() As String
    Dim msg As String, was As Object, o As Variant, n As Long, before As Long, track As Boolean, hand As Collection, a As Long, b As Long, k As Long, todo As Collection
    If Not StillOpen() Then SKW_FsChange = "The document this window was opened for is closed. Close this window and open it again.": Exit Function
    before = SKW_FsWill(): a = mA: b = mB: k = mStory
    SKW_FsCount
    msg = SKW_FsWrong()
    If Len(msg) > 0 Then SKW_FsChange = msg: Exit Function
    If SKW_FsWill() <> before Or a <> mA Or (mWhat = "sel" And (b <> mB Or k <> mStory)) Then
        SKW_FsChange = "The document or the selection changed since it was counted, so it is counted again and nothing was changed. Press Change again."
        Exit Function
    End If
    If before = 0 Then SKW_FsChange = SKW_FsHead(): Exit Function
    msg = SKW_Begin("Change Fonts and Spacing", True)
    If Len(msg) > 0 Then SKW_FsChange = msg: Exit Function
    track = mDoc.TrackRevisions
    SKW_UndoMark mDoc
    On Error GoTo Fail
    mDoc.TrackRevisions = False
    Select Case mWhat
        Case "styles", "tstyles"
            If mHand And mWhat = "styles" Then Set hand = ByHand()      ' read before the styles change
            Set was = Looks()
            For Each o In StylesLacking()
                SetStyle o
            Next
            KeepOthers was
            If Not hand Is Nothing Then
                For Each o In hand
                    SetText o
                Next
            End If
        Case Else
            If mWhat = "tables" Then Set todo = TablesLacking() Else Set todo = Lacking(mDoc.ActiveWindow.Selection.Range, False)
            For Each o In todo
                SetText o
            Next
    End Select
    mDoc.TrackRevisions = track
    On Error GoTo 0
    SKW_Finish
    msg = Goal()
    ReadRows
    SKW_FsCount
    n = before - SKW_FsWill()
    SKW_FsChange = "Changed " & Format$(n, "#,##0") & " of " & Format$(before, "#,##0") & " to " & msg & ". One Ctrl+Z puts it back." & _
        IIf(SKW_FsWill() > 0, " Word did not take the change in the rest.", "")
    Exit Function
Fail:
    msg = Err.Description
    Resume PutBack
PutBack:
    On Error Resume Next
    mDoc.TrackRevisions = track
    SKW_Finish
    SKW_PutBack mDoc
    ReadRows
    SKW_FsCount
    SKW_FsChange = "Word stopped (" & msg & "), so the change was put back." & IIf(SKW_FsWill() <> before, " Check the document: press Ctrl+Z if anything is still changed.", "")
End Function

' Reads the document again, after changes made by hand or another selection.
Public Function SKW_FsAgain() As String
    If Not StillOpen() Then SKW_FsAgain = "The document this window was opened for is closed. Close this window and open it again.": Exit Function
    ReadRows
    SKW_FsFill
    SKW_FsCount
End Function

' ---------------------------------------------------------------------
' The tool
' ---------------------------------------------------------------------

' Sets the font, the size or the line spacing of the styles you tick, of table styles, of the text in every table or of the selection. Each box is filled with the effort's or the Global value and says which; pick another for this document only. It says how many will change first. One Ctrl+Z puts it back.
Public Sub ChangeFontsAndSpacing()
    Dim msg As String
    If Documents.Count = 0 Then SKW_Say "Open a document first.": Exit Sub
    If SKW_IsQuiet() Then Exit Sub
    msg = SKW_FsOpen()
    If Len(msg) > 0 Then SKW_Say msg: Exit Sub
    frmSKWFontSpace.Show vbModeless
End Sub
