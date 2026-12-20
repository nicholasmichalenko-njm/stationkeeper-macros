Attribute VB_Name = "SKW_HFShapes"
' =====================================================================
' Stationkeeper Tools: Remove Shapes from Headers and Footers (1.42.0, M-HS; open item 190).
' The direction: claude/stationkeeper-header-footer-shapes-direction.md (his seven answers of 2026-12-18).
'   RemoveHeaderFooterShapes    opens a window beside the document that lists the shapes in the headers
'                               and footers in five groups (Pictures, Watermarks, Text boxes, Drawn shapes
'                               and lines, Charts and objects), each group opening to its items, and a line
'                               apart for shapes that hold a page number or other field (left unticked).
'                               Tick and press Remove: they go from the open document in one Undo step.
' Whole document visits each header and footer once (one linked to the section before is the same story,
' cleaned at its source). This section works on the section the cursor is in: a header or footer of it
' that is linked to the section before is unlinked first, so earlier sections keep theirs.
' Word's HeaderFooter.Shapes returns the shapes of every header and footer in the document, so the shapes
' of one header or footer are taken from its own range (SKW_HfFloats). SKW_Headers counts with it too (D36).
' The window (frmSKWHFShapes) calls the functions here; the tests call them too.
' =====================================================================
Option Explicit

Private Const GROUPS As String = "pic|wm|tb|drawn|obj|field"
Private mItems As Collection        ' each a Dictionary: key, grp, kind, where, name, size, words, ticked, hidden, unlink, float, obj, hf, sec, part, idx
Private mScope As String            ' "doc" or "section"
Private mHere As Long               ' the section the cursor was in at the scan
Private mDoc As Object              ' the document scanned
Private mNotes As Collection        ' the unlink and follow lines, for This section

' ---------------------------------------------------------------------
' The floating shapes of one header or footer only (D36). HeaderFooter.Shapes holds every header's and
' footer's shapes, so they are read from the header's own range and kept only when anchored in its story.
' ---------------------------------------------------------------------
Public Function SKW_HfFloats(ByVal hf As Object) As Collection
    Dim c As New Collection, sr As Object, i As Long, st As Long, sh As Object, ast As Long, inside As Boolean
    On Error Resume Next
    st = hf.Range.StoryType
    Set sr = hf.Range.ShapeRange
    If Err.Number <> 0 Then Set sr = Nothing
    Err.Clear
    If Not sr Is Nothing Then
        For i = 1 To sr.Count
            Set sh = Nothing
            Set sh = sr.Item(i)
            If Not sh Is Nothing Then
                ast = -1: inside = False
                ast = sh.Anchor.StoryType
                inside = sh.Anchor.InRange(hf.Range)
                If ast = st And inside Then c.Add sh
            End If
        Next
    Else
        ' No shape range for this range: every header's and footer's shapes, kept when anchored here.
        For Each sh In hf.Shapes
            ast = -1: inside = False
            ast = sh.Anchor.StoryType
            inside = sh.Anchor.InRange(hf.Range)
            If ast = st And inside Then c.Add sh
        Next
    End If
    Err.Clear
    Set SKW_HfFloats = c
End Function

Public Function SKW_HfFloatCount(ByVal hf As Object) As Long
    SKW_HfFloatCount = SKW_HfFloats(hf).Count
End Function

' ---------------------------------------------------------------------
' Words
' ---------------------------------------------------------------------
Public Function SKW_HsGroupName(ByVal grp As String) As String
    Select Case grp
        Case "pic": SKW_HsGroupName = "Pictures"
        Case "wm": SKW_HsGroupName = "Watermarks"
        Case "tb": SKW_HsGroupName = "Text boxes"
        Case "drawn": SKW_HsGroupName = "Drawn shapes and lines"
        Case "obj": SKW_HsGroupName = "Charts and objects"
        Case "field": SKW_HsGroupName = "Holds a page number or other field"
    End Select
End Function

' A length in points as inches, with a period whatever the PC's settings say, and a 0 before it under an inch ("0.56").
Private Function InchText(ByVal pts As Single) As String
    Dim s As String
    s = Trim$(Str$(Round(pts / 72, 2)))
    If Left$(s, 1) = "." Then s = "0" & s
    InchText = s
End Function

Private Function WhereText(ByVal secIdx As Long, ByVal isHeader As Boolean, ByVal idx As Long) As String
    WhereText = "Section " & secIdx & " " & IIf(isHeader, "header", "footer") & _
        Choose(idx, "", " (first page)", " (even pages)")
End Function

Private Function OneLine(ByVal s As String) As String
    s = Replace(Replace(Replace(Replace(s, vbCr, " "), vbLf, " "), Chr$(11), " "), Chr$(7), "")
    s = Replace(s, vbTab, " ")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    s = Trim$(s)
    If Len(s) > 40 Then s = Left$(s, 40) & "..."
    OneLine = s
End Function

' What kind a floating shape is, and its group ("" = never touched or listed).
Private Function FloatKind(ByVal sh As Object, ByRef grp As String) As String
    Dim nm As String, t As Long
    On Error Resume Next
    nm = LCase$(sh.Name)
    t = sh.Type
    ' Word's own watermarks, by the names its Watermark button gives them.
    If Left$(nm, 24) = "powerpluswatermarkobject" Then grp = "wm": FloatKind = "Watermark (text)": Exit Function
    If Left$(nm, 20) = "wordpicturewatermark" Then grp = "wm": FloatKind = "Watermark (picture)": Exit Function
    Select Case t
        Case 13: grp = "pic": FloatKind = "Picture"
        Case 11: grp = "pic": FloatKind = "Linked picture"
        Case 28: grp = "pic": FloatKind = "Graphic"
        Case 29: grp = "pic": FloatKind = "Linked graphic"
        Case 15: grp = "wm": FloatKind = "WordArt"
        Case 17: grp = "tb": FloatKind = "Text box"
        Case 1: grp = "drawn": FloatKind = "Shape"
        Case 9: grp = "drawn": FloatKind = "Line"
        Case 5: grp = "drawn": FloatKind = "Freeform"
        Case 2: grp = "drawn": FloatKind = "Callout"
        Case 20: grp = "drawn": FloatKind = "Drawing canvas"
        Case 6: grp = "drawn": FloatKind = "Group"
        Case 22, 23: grp = "drawn": FloatKind = "Ink"
        Case 3: grp = "obj": FloatKind = "Chart"
        Case 24: grp = "obj": FloatKind = "SmartArt"
        Case 21: grp = "obj": FloatKind = "Diagram"
        Case 7: grp = "obj": FloatKind = "Embedded object"
        Case 10: grp = "obj": FloatKind = "Linked object"
        Case 8, 12: grp = "obj": FloatKind = "Control"
        Case 30: grp = "obj": FloatKind = "3D model"
        Case 31: grp = "obj": FloatKind = "Linked 3D model"
        Case 16: grp = "obj": FloatKind = "Media"
        Case 26: grp = "obj": FloatKind = "Web video"
        Case 18: grp = "": FloatKind = ""                  ' script anchor: never touched
        Case Else: grp = "drawn": FloatKind = "Shape"
    End Select
End Function

Private Function InlineKind(ByVal ils As Object, ByRef grp As String) As String
    Dim t As Long
    On Error Resume Next
    t = ils.Type
    Select Case t
        Case 3: grp = "pic": InlineKind = "Picture"
        Case 4: grp = "pic": InlineKind = "Linked picture"
        Case 8: grp = "pic": InlineKind = "Picture line"
        Case 9: grp = "pic": InlineKind = "Linked picture line"
        Case 19: grp = "pic": InlineKind = "Graphic"
        Case 20: grp = "pic": InlineKind = "Linked graphic"
        Case 6: grp = "drawn": InlineKind = "Horizontal line"
        Case 14: grp = "drawn": InlineKind = "Drawing canvas"
        Case 12: grp = "obj": InlineKind = "Chart"
        Case 15: grp = "obj": InlineKind = "SmartArt"
        Case 13: grp = "obj": InlineKind = "Diagram"
        Case 1: grp = "obj": InlineKind = "Embedded object"
        Case 2: grp = "obj": InlineKind = "Linked object"
        Case 5: grp = "obj": InlineKind = "Control"
        Case 17: grp = "obj": InlineKind = "3D model"
        Case 18: grp = "obj": InlineKind = "Linked 3D model"
        Case 16: grp = "obj": InlineKind = "Web video"
        Case Else: grp = "": InlineKind = ""                ' picture bullets, script and OWS anchors: never touched
    End Select
End Function

' Does this shape's text hold a field (PAGE, NUMPAGES, DATE, STYLEREF...)? A group or canvas: any of its pieces.
Private Function HoldsField(ByVal sh As Object) As Boolean
    Dim n As Long, i As Long, t As Long, has As Boolean
    On Error Resume Next
    t = sh.Type
    If t = 6 Then
        n = 0: n = sh.GroupItems.Count
        For i = 1 To n
            If HoldsField(sh.GroupItems(i)) Then HoldsField = True: Exit Function
        Next
        Exit Function
    End If
    If t = 20 Then
        n = 0: n = sh.CanvasItems.Count
        For i = 1 To n
            If HoldsField(sh.CanvasItems(i)) Then HoldsField = True: Exit Function
        Next
        Exit Function
    End If
    has = False: has = sh.TextFrame.HasText
    If has Then
        n = 0: n = sh.TextFrame.TextRange.Fields.Count
        HoldsField = (n > 0)
    End If
End Function

Private Function FirstWords(ByVal sh As Object) As String
    Dim s As String, has As Boolean, t As Long
    On Error Resume Next
    t = sh.Type
    If t = 15 Then
        s = sh.TextEffect.Text
    Else
        has = False: has = sh.TextFrame.HasText
        If has Then s = sh.TextFrame.TextRange.Text
    End If
    FirstWords = OneLine(s)
End Function

Private Function Hidden(ByVal sec As Object, ByVal idx As Long) As Boolean
    On Error Resume Next
    If idx = 2 Then Hidden = Not sec.PageSetup.DifferentFirstPageHeaderFooter
    If idx = 3 Then Hidden = Not sec.PageSetup.OddAndEvenPagesHeaderFooter
End Function

' ---------------------------------------------------------------------
' The scan
' ---------------------------------------------------------------------
Private Function NewItem(ByVal key As String, ByVal grp As String, ByVal kind As String, ByVal where As String, ByVal nm As String, _
                         ByVal size As String, ByVal words As String, ByVal hid As Boolean, ByVal unl As Boolean, ByVal isFloat As Boolean, _
                         ByVal obj As Object, ByVal hf As Object, ByVal secIdx As Long, ByVal isHeader As Boolean, ByVal idx As Long) As Object
    Dim x As Object
    Set x = CreateObject("Scripting.Dictionary")
    x("key") = key: x("grp") = grp: x("kind") = kind: x("where") = where: x("name") = nm
    x("size") = size: x("words") = words: x("ticked") = False: x("hidden") = hid: x("unlink") = unl
    x("float") = isFloat: Set x("obj") = obj: Set x("hf") = hf
    x("sec") = secIdx: x("header") = isHeader: x("idx") = idx
    Set NewItem = x
End Function

' Every listed shape in scope, in story order (floating ones, then in-line ones). notes gets This section's lines.
Private Function Scan(ByVal d As Object, ByVal scope As String, ByVal here As Long, ByVal notes As Collection) As Collection
    Dim c As New Collection, s As Object, i As Long, j As Long, n As Long, part As Variant, idx As Variant, hf As Object
    Dim linked As Boolean, isHeader As Boolean, sh As Object, ils As Object, grp As String, kind As String, k As Long
    Dim where As String, hid As Boolean, before As Long, nm As String, follow As String, f As Object, wasSaved As Boolean
    wasSaved = d.Saved
    n = d.Sections.Count
    For i = 1 To n
        If scope = "doc" Or i = here Then
            Set s = d.Sections(i)
            For Each part In Array("h", "f")
                isHeader = (part = "h")
                For Each idx In Array(1, 2, 3)
                    If isHeader Then Set hf = s.Headers(idx) Else Set hf = s.Footers(idx)
                    linked = False
                    If i > 1 Then linked = hf.LinkToPrevious
                    If scope = "doc" And linked Then GoTo NextStory
                    where = WhereText(i, isHeader, CLng(idx))
                    hid = Hidden(s, CLng(idx))
                    before = c.Count
                    k = 0
                    For Each sh In SKW_HfFloats(hf)
                        kind = FloatKind(sh, grp)
                        If Len(grp) > 0 Then
                            If HoldsField(sh) Then grp = "field"
                            k = k + 1
                            nm = "": On Error Resume Next: nm = sh.Name: On Error GoTo 0
                            c.Add NewItem(i & "|" & part & "|" & idx & "|F|" & k, grp, kind, where, nm, _
                                InchText(sh.Width) & " x " & InchText(sh.Height) & " in", FirstWords(sh), hid, linked, True, sh, hf, i, isHeader, CLng(idx))
                        End If
                    Next
                    k = 0
                    For Each ils In hf.Range.InlineShapes
                        kind = InlineKind(ils, grp)
                        If Len(grp) > 0 Then
                            k = k + 1
                            c.Add NewItem(i & "|" & part & "|" & idx & "|I|" & k, grp, kind, where, "In line with text", _
                                InchText(ils.Width) & " x " & InchText(ils.Height) & " in", "", hid, linked, False, ils, hf, i, isHeader, CLng(idx))
                        End If
                    Next
                    If scope = "section" And c.Count > before And Not notes Is Nothing Then
                        If linked Then
                            notes.Add "Section " & i & "'s " & IIf(isHeader, "header", "footer") & Choose(idx, "", " (first page)", " (even pages)") & _
                                " is linked to section " & (i - 1) & "'s: it will be unlinked first, so only section " & i & " changes."
                        End If
                        follow = ""
                        For j = i + 1 To n
                            If isHeader Then Set f = d.Sections(j).Headers(idx) Else Set f = d.Sections(j).Footers(idx)
                            If Not f.LinkToPrevious Then Exit For
                            follow = follow & IIf(Len(follow) > 0, ", ", "") & j
                        Next
                        If Len(follow) > 0 Then
                            notes.Add IIf(InStr(follow, ",") > 0, "Sections " & follow & " follow", "Section " & follow & " follows") & " section " & i & "'s " & _
                                IIf(isHeader, "header", "footer") & Choose(idx, "", " (first page)", " (even pages)") & " and change with it (Word's own rule)."
                        End If
                    End If
NextStory:
                Next
            Next
        End If
    Next
    ' Reading a header or footer a section has never used makes Word mark the document changed; nothing a person sees has.
    If wasSaved And Not d.Saved Then d.Saved = True
    Set Scan = c
End Function

' Scans the document in front. scope: "doc" (whole document) or "section" (the section the cursor is in). Nothing is ticked.
Public Function SKW_HsScan(ByVal scope As String) As String
    If Documents.Count = 0 Then SKW_HsScan = "Open a document first.": Exit Function
    Set mDoc = ActiveDocument
    mScope = IIf(LCase$(scope) = "section", "section", "doc")
    mHere = 1
    On Error Resume Next
    mHere = Selection.Sections(1).Index
    On Error GoTo 0
    Set mNotes = New Collection
    Set mItems = Scan(mDoc, mScope, mHere, mNotes)
    SKW_HsScan = mItems.Count & " shape(s) found in the headers and footers" & IIf(mScope = "section", " of section " & mHere, "") & "."
End Function

Public Function SKW_HsScope() As String
    SKW_HsScope = mScope
End Function

Public Function SKW_HsHere() As Long
    SKW_HsHere = mHere
End Function

Public Function SKW_HsNotes() As String
    Dim v As Variant, s As String
    If mNotes Is Nothing Then Exit Function
    For Each v In mNotes
        s = s & IIf(Len(s) > 0, vbCr, "") & v
    Next
    SKW_HsNotes = s
End Function

' The groups the scan found, in order: one "grp|caption|count|state" line each (state: 0 none, 1 some, 2 all ticked).
Public Function SKW_HsGroups() As String
    Dim g As Variant, s As String, n As Long
    For Each g In Split(GROUPS, "|")
        n = GroupCount(CStr(g))
        If n > 0 Then
            s = s & IIf(Len(s) > 0, vbLf, "") & g & "|" & SKW_HsGroupName(CStr(g)) & " (" & n & "): " & GroupWhere(CStr(g)) & "|" & n & "|" & SKW_HsGroupState(CStr(g))
        End If
    Next
    SKW_HsGroups = s
End Function

Private Function GroupCount(ByVal grp As String) As Long
    Dim x As Object
    If mItems Is Nothing Then Exit Function
    For Each x In mItems
        If x("grp") = grp Then GroupCount = GroupCount + 1
    Next
End Function

Private Function GroupWhere(ByVal grp As String) As String
    Dim x As Object, s As String
    For Each x In mItems
        If x("grp") = grp And InStr("|" & s & "|", "|" & x("where") & "|") = 0 Then s = s & IIf(Len(s) > 0, "|", "") & x("where")
    Next
    GroupWhere = Replace(s, "|", ", ")
End Function

Public Function SKW_HsGroupState(ByVal grp As String) As Long
    Dim x As Object, n As Long, t As Long
    If mItems Is Nothing Then Exit Function
    For Each x In mItems
        If x("grp") = grp Then
            n = n + 1
            If x("ticked") Then t = t + 1
        End If
    Next
    If t = 0 Then
        SKW_HsGroupState = 0
    ElseIf t = n Then
        SKW_HsGroupState = 2
    Else
        SKW_HsGroupState = 1
    End If
End Function

' A group's items: one line each, key, kind, where, name, size, words and ticked (1 or 0), apart by tabs.
Public Function SKW_HsItems(ByVal grp As String) As String
    Dim x As Object, s As String
    If mItems Is Nothing Then Exit Function
    For Each x In mItems
        If x("grp") = grp Then
            ' 1.42.0 fix: fields apart by a tab, since the key itself holds "|" (the PC's first run split it).
            s = s & IIf(Len(s) > 0, vbLf, "") & x("key") & vbTab & x("kind") & vbTab & x("where") & IIf(x("hidden"), " (not shown on any page)", "") & vbTab & _
                Replace(x("name"), vbTab, " ") & vbTab & x("size") & vbTab & x("words") & vbTab & IIf(x("ticked"), "1", "0")
        End If
    Next
    SKW_HsItems = s
End Function

Public Sub SKW_HsTick(ByVal key As String, ByVal onOff As Boolean)
    Dim x As Object
    If mItems Is Nothing Then Exit Sub
    For Each x In mItems
        If x("key") = key Then x("ticked") = onOff
    Next
End Sub

' A group's tick: ticks every row, or clears every row when all were ticked.
Public Sub SKW_HsTickGroup(ByVal grp As String, ByVal onOff As Boolean)
    Dim x As Object
    If mItems Is Nothing Then Exit Sub
    For Each x In mItems
        If x("grp") = grp Then x("ticked") = onOff
    Next
End Sub

' All: ticks every group (the field line too, as he ticks it), or clears every group.
Public Sub SKW_HsTickAll(ByVal onOff As Boolean)
    Dim x As Object
    If mItems Is Nothing Then Exit Sub
    For Each x In mItems
        If x("grp") <> "field" Or Not onOff Then x("ticked") = onOff
    Next
End Sub

Public Function SKW_HsTickedCount() As Long
    Dim x As Object
    If mItems Is Nothing Then Exit Function
    For Each x In mItems
        If x("ticked") Then SKW_HsTickedCount = SKW_HsTickedCount + 1
    Next
End Function

' The header or footer itself, fetched afresh from its section: a HeaderFooter kept from a scan can stand for
' another section's once headers are linked or unlinked (the PC's first run: a kept one unlinked nothing).
Private Function HfOf(ByVal d As Object, ByVal secIdx As Long, ByVal isHeader As Boolean, ByVal idx As Long) As Object
    If isHeader Then Set HfOf = d.Sections(secIdx).Headers(idx) Else Set HfOf = d.Sections(secIdx).Footers(idx)
End Function

Private Function ItemOf(ByVal key As String) As Object
    Dim x As Object
    If mItems Is Nothing Then Exit Function
    For Each x In mItems
        If x("key") = key Then Set ItemOf = x: Exit Function
    Next
End Function

' ---------------------------------------------------------------------
' Show: takes the document to the shape and selects it; the window stays open.
' ---------------------------------------------------------------------
Public Function SKW_HsShow(ByVal key As String) As String
    Dim x As Object
    Set x = ItemOf(key)
    If x Is Nothing Then SKW_HsShow = "Pick a row first.": Exit Function
    If x("hidden") Then
        SKW_HsShow = "This one is in " & x("where") & ", which no page shows (" & _
            IIf(x("idx") = 2, "Different first page", "Different odd and even pages") & " is off for section " & x("sec") & "), so it cannot be shown on a page."
        Exit Function
    End If
    On Error GoTo Fail
    mDoc.Activate
    If ActiveWindow.View.Type <> wdPrintView Then ActiveWindow.View.Type = wdPrintView
    HfOf(mDoc, x("sec"), x("header"), x("idx")).Range.Select
    x("obj").Select
    SKW_HsShow = "Shown: " & x("kind") & " in " & x("where") & "."
    Exit Function
Fail:
    SKW_HsShow = "Word could not go to it (" & Err.Description & "). If the document changed, close this window and open it again."
End Function

' ---------------------------------------------------------------------
' Remove: the ticked shapes go from the open document in one Undo step.
' ---------------------------------------------------------------------
Private Function Same(ByVal a As Collection, ByVal b As Collection) As Boolean
    Dim i As Long
    If a.Count <> b.Count Then Exit Function
    For i = 1 To a.Count
        If a(i)("key") <> b(i)("key") Or a(i)("kind") <> b(i)("kind") Or a(i)("name") <> b(i)("name") Then Exit Function
    Next
    Same = True
End Function

Public Function SKW_HsRemove() As String
    Dim x As Object, y As Object, fresh As Collection, ticked As Object, msg As String, i As Long, g As Variant, per As Object
    Dim unl As Object, v As Variant, hf As Object, done As String, kept As Long, gone As Long, failed As Long, unlinked As String, pw As Single
    If mItems Is Nothing Or mDoc Is Nothing Then SKW_HsRemove = "Nothing is listed yet.": Exit Function
    If SKW_HsTickedCount() = 0 Then SKW_HsRemove = "Tick what to remove first.": Exit Function
    On Error Resume Next
    mDoc.Activate
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        SKW_HsRemove = "The document this list was made for is closed. Close this window and open it again."
        Exit Function
    End If
    On Error GoTo 0
    ' The list must still be the document's: a person can work in the document while the window is open.
    Set fresh = Scan(mDoc, mScope, mHere, Nothing)
    If Not Same(mItems, fresh) Then
        SKW_HsScan mScope
        SKW_HsRemove = "The headers and footers changed since the list was made, so it is made again and nothing was removed. Tick and press Remove again."
        Exit Function
    End If
    Set ticked = CreateObject("Scripting.Dictionary")
    Set unl = CreateObject("Scripting.Dictionary")
    For Each x In mItems
        If x("ticked") Then
            ticked(x("key")) = x("grp")
            If x("unlink") Then unl(x("sec") & "|" & IIf(x("header"), "h", "f") & "|" & x("idx")) = True
        End If
        If x("grp") = "field" And Not x("ticked") Then kept = kept + 1
    Next
    msg = SKW_Begin("Remove header and footer shapes", True)
    If Len(msg) > 0 Then SKW_HsRemove = msg: Exit Function
    On Error GoTo Fail
    ' This section: a linked header or footer is given its own copy first, so earlier sections keep theirs.
    For Each v In unl.Keys
        ' Word fault (the PC, 2026-12-19): once a section's PageSetup has been read (the scan's Hidden does, and so
        ' can the person or another tool), setting LinkToPrevious = False on that section's header links the section
        ' before instead and leaves this one linked. Reading another section's PageSetup first clears it; a linked
        ' header is never in section 1, so section 1 is always another.
        pw = mDoc.Sections(1).PageSetup.PageWidth
        Set hf = HfOf(mDoc, CLng(Split(v, "|")(0)), Split(v, "|")(1) = "h", CLng(Split(v, "|")(2)))
        hf.LinkToPrevious = False
        If hf.LinkToPrevious Then Err.Raise vbObjectError + 1, , WhereText(CLng(Split(v, "|")(0)), Split(v, "|")(1) = "h", CLng(Split(v, "|")(2))) & " could not be unlinked"
        unlinked = unlinked & IIf(Len(unlinked) > 0, ", ", "") & WhereText(CLng(Split(v, "|")(0)), Split(v, "|")(1) = "h", CLng(Split(v, "|")(2)))
    Next
    If unl.Count > 0 Then Set fresh = Scan(mDoc, mScope, mHere, Nothing)
    Set per = CreateObject("Scripting.Dictionary")
    ' From the last back, so earlier ones keep their place.
    For i = fresh.Count To 1 Step -1
        Set y = fresh(i)
        If ticked.Exists(y("key")) Then
            On Error Resume Next
            y("obj").Delete
            If Err.Number = 0 Then
                gone = gone + 1
                per(ticked(y("key"))) = per(ticked(y("key"))) + 1
            Else
                failed = failed + 1
            End If
            Err.Clear
            On Error GoTo Fail
        End If
    Next
    SKW_Finish
    For Each g In Split(GROUPS, "|")
        If per.Exists(CStr(g)) Then done = done & IIf(Len(done) > 0, ", ", "") & SKW_HsGroupName(CStr(g)) & " " & per(CStr(g))
    Next
    msg = "Removed " & gone & ": " & done & "."
    If failed > 0 Then msg = msg & " " & failed & " could not be removed."
    If kept > 0 Then msg = msg & " Kept " & kept & " that hold" & IIf(kept = 1, "s", "") & " a page number or other field."
    If Len(unlinked) > 0 Then msg = msg & " Unlinked first from the section before: " & unlinked & "."
    msg = msg & " One Ctrl+Z puts them all back."
    SKW_HsScan mScope
    SKW_HsRemove = msg
    Exit Function
Fail:
    msg = "Word stopped the removal (" & Err.Description & ") after " & gone & " shape(s). One Ctrl+Z puts back what was done."
    SKW_Finish
    SKW_HsScan mScope
    SKW_HsRemove = msg
End Function

' ---------------------------------------------------------------------
' The tool
' ---------------------------------------------------------------------

' Lists the pictures, watermarks, text boxes, drawn shapes and objects in the headers and footers, in groups that open to each shape, with Show. Tick and press Remove: they go from the open document, and one Ctrl+Z puts them back. Shapes holding a page number stay unless ticked.
Public Sub RemoveHeaderFooterShapes()
    If Documents.Count = 0 Then SKW_Say "Open a document first.": Exit Sub
    If SKW_IsQuiet() Then Exit Sub
    SKW_HsScan "doc"
    frmSKWHFShapes.Show vbModeless
End Sub
