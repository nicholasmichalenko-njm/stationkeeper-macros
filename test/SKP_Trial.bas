Attribute VB_Name = "SKP_Trial"
' A try of the PowerPoint tools on a large made-up deck (open item 300, LD-1). Run by tools\trial_large_deck.ps1, which puts
' this module into a copy of the kit. It never ships and is not in the kit. Each function takes and returns text.
' It opens only the deck it is given and closes only that one.
Option Explicit
Private mPP As Object
Private mMine As Boolean
Private mDeck As Object

Private Function Secs(ByVal t0 As Double) As String
    Dim t As Double
    t = Timer - t0
    If t < 0 Then t = t + 86400
    Secs = Format$(t, "0.00") & " s"
End Function

Private Function Failed(ByVal what As String) As String
    Failed = what & ": ERROR " & Err.Number & " " & Err.Description
End Function

' Opens the deck in a window (Show needs one) and hands it to the tools.
Public Function TL_Open(ByVal path As String) As String
    Dim t0 As Double
    On Error GoTo Bad
    SKW_Quiet = True
    Set mPP = CreateObject("PowerPoint.Application")
    mMine = (mPP.Presentations.Count = 0)
    t0 = Timer
    Set mDeck = mPP.Presentations.Open(FileName:=path, ReadOnly:=0, Untitled:=0, WithWindow:=-1)
    Set SKP_TestDeck = mDeck
    TL_Open = "opened, " & mDeck.Slides.Count & " slides, PowerPoint " & mPP.Version & "." & mPP.Build & ": " & Secs(t0)
    Exit Function
Bad:
    TL_Open = Failed("open")
End Function

Public Function TL_Close(ByVal arg As String) As String
    On Error Resume Next
    Set SKP_TestDeck = Nothing
    mDeck.Saved = -1
    mDeck.Close
    Set mDeck = Nothing
    If mMine And mPP.Presentations.Count = 0 Then mPP.Quit
    Set mPP = Nothing
    TL_Close = "closed"
End Function

' What the deck maker cannot make: SmartArt on every 20th slide, two more masters with slides on them. Saves the deck.
Public Function TL_Prepare(ByVal arg As String) As String
    Dim i As Long, k As Long, n As Long, sh As Object, d As Object, t0 As Double, lay As Long, j As Long, nM As Long
    On Error GoTo Bad
    t0 = Timer
    For i = 20 To mDeck.Slides.Count Step 20
        Set sh = mDeck.Slides(i).Shapes.AddSmartArt(mPP.SmartArtLayouts(1), 500, 380, 400, 140)
        For k = 1 To sh.SmartArt.AllNodes.Count
            sh.SmartArt.AllNodes(k).TextFrame2.TextRange.Text = IIf(k = 1, "Operators utilize the log", "Survey step " & k)
        Next
        n = n + 1
    Next
    For j = 1 To 2
        Set d = mDeck.Designs.Clone(mDeck.Designs(1))
        d.Name = "Kestrel Partner " & j
        For i = 10 * j To mDeck.Slides.Count Step 40
            lay = mDeck.Slides(i).CustomLayout.Index
            mDeck.Slides(i).CustomLayout = d.SlideMaster.CustomLayouts(lay)
            nM = nM + 1
        Next
    Next
    mDeck.Save
    TL_Prepare = n & " SmartArt, " & mDeck.Designs.Count & " masters, " & nM & " slides moved to the new ones: " & Secs(t0)
    Exit Function
Bad:
    TL_Prepare = Failed("prepare (SmartArt " & n & ", moved " & nM & ")")
End Function

' ---------------------------------------------------------------------
' Reading every word, four ways
' ---------------------------------------------------------------------
Private Function Tidy(ByVal s As String) As String
    s = Replace(s, vbLf, vbCr)
    Do While InStr(s, vbCr & vbCr) > 0
        s = Replace(s, vbCr & vbCr, vbCr)
    Loop
    If Left$(s, 1) = vbCr Then s = Mid$(s, 2)
    If Right$(s, 1) = vbCr Then s = Left$(s, Len(s) - 1)
    Tidy = s
End Function

' 1. Asked shape by shape: each shape's words in one call. Slide number -> its words (the notes apart, under "n" & number).
Private Function ByShape(ByRef nPlaces As Long) As Object
    Dim m As Object, sld As Object, sh As Object, tr As Object, s As String
    Set m = CreateObject("Scripting.Dictionary")
    For Each sld In mDeck.Slides
        s = ""
        For Each sh In SKP_Shapes(sld)
            For Each tr In SKP_TextRanges(sh)
                nPlaces = nPlaces + 1
                s = s & tr.Text & vbCr
            Next
        Next
        m(CStr(sld.SlideIndex)) = Tidy(s)
        m("n" & sld.SlideIndex) = Tidy(SKP_NotesText(sld))
    Next
    Set ByShape = m
End Function

Private Function Letters(ByVal m As Object) As Long
    Dim k As Variant
    For Each k In m.Keys
        Letters = Letters + Len(m(k))
    Next
End Function

Public Function TL_ReadShapes(ByVal arg As String) As String
    Dim t0 As Double, m As Object, n As Long
    On Error GoTo Bad
    t0 = Timer
    Set m = ByShape(n)
    TL_ReadShapes = "shape by shape, words only: " & n & " places, " & Letters(m) & " letters: " & Secs(t0)
    Exit Function
Bad:
    TL_ReadShapes = Failed("shape by shape")
End Function

' 2. The same with each run's font, size and bold, as the Format checks read.
Public Function TL_ReadRuns(ByVal arg As String) As String
    Dim t0 As Double, sld As Object, sh As Object, tr As Object, rn As Object, n As Long, x As Double, L As Long, f As String
    On Error GoTo Bad
    t0 = Timer
    For Each sld In mDeck.Slides
        For Each sh In SKP_Shapes(sld)
            For Each tr In SKP_TextRanges(sh)
                For Each rn In tr.Runs
                    n = n + 1
                    L = L + Len(rn.Text)
                    f = rn.Font.Name
                    x = x + rn.Font.Size + Abs(rn.Font.Bold)
                Next
            Next
        Next
    Next
    TL_ReadRuns = "run by run, with font, size and bold: " & n & " runs, " & L & " letters: " & Secs(t0)
    Exit Function
Bad:
    TL_ReadRuns = Failed("run by run")
End Function

Public Function TL_ReadSmartArt(ByVal arg As String) As String
    Dim t0 As Double, sld As Object, sh As Object, i As Long, c As Long, n As Long, nS As Long, s As String
    On Error GoTo Bad
    t0 = Timer
    For Each sld In mDeck.Slides
        For Each sh In sld.Shapes
            If sh.HasSmartArt Then
                nS = nS + 1
                c = sh.SmartArt.AllNodes.Count
                For i = 1 To c
                    s = sh.SmartArt.AllNodes(i).TextFrame2.TextRange.Text
                    n = n + 1
                Next
            End If
        Next
    Next
    TL_ReadSmartArt = "SmartArt: " & nS & " with " & n & " boxes of words: " & Secs(t0)
    Exit Function
Bad:
    TL_ReadSmartArt = Failed("SmartArt")
End Function

Private Function Dom() As Object
    Set Dom = CreateObject("MSXML2.DOMDocument.6.0")
    Dom.async = False
    Dom.validateOnParse = False
    Dom.preserveWhiteSpace = True                          ' else a space at the end of a run is lost
    Dom.setProperty "ProhibitDTD", False
End Function

Private Sub Spaces(ByVal x As Object)
    x.setProperty "SelectionLanguage", "XPath"
    x.setProperty "SelectionNamespaces", "xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main' xmlns:p='http://schemas.openxmlformats.org/presentationml/2006/main' xmlns:pkg='http://schemas.microsoft.com/office/2006/xmlPackage' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'"
End Sub

' The words under a slide's or a notes page's tree, one line for each paragraph.
Private Function WordsIn(ByVal root As Object, ByVal notes As Boolean) As String
    Dim p As Object, t As Object, s As String, one As String
    For Each p In root.selectNodes(IIf(notes, ".//p:sp[p:nvSpPr/p:nvPr/p:ph/@type='body']", ".") & "//a:p")
        one = ""
        For Each t In p.selectNodes("a:r/a:t | a:fld/a:t | a:br")
            If t.baseName = "br" Then one = one & Chr$(11) Else one = one & t.Text
        Next
        s = s & one & vbCr
    Next
    WordsIn = Tidy(s)
End Function

' How many of the slides' words read from the file are the same as PowerPoint gives.
Private Function SameAs(ByVal a As Object, ByVal b As Object) As String
    Dim k As Variant, same As Long, first As String, nNotes As Long
    For Each k In a.Keys
        If b.Exists(k) Then
            If a(k) = b(k) Then
                same = same + 1
            ElseIf Len(first) = 0 Then
                first = k
            End If
        ElseIf Len(a(k)) = 0 Then
            same = same + 1                      ' no notes page
        ElseIf Len(first) = 0 Then
            first = k & " (missing)"
        End If
    Next
    SameAs = same & " of " & a.Count & " the same as PowerPoint gives" & IIf(Len(first) > 0, ", first that differs " & first, "")
End Function

' 3. One XML file of the whole deck, written by PowerPoint (format 34), read here.
Public Function TL_ReadXml(ByVal path As String) As String
    Dim t0 As Double, x As Object, pt As Object, nm As String, m As Object, s As String, part As String, num As String, n As Long, ids As Object, i As Long
    On Error GoTo Bad
    t0 = Timer
    part = "saving"
    mDeck.SaveCopyAs path, 34
    s = "one XML file: saved " & Secs(t0) & " (" & Format$(FileLen(path) / 1048576, "0.0") & " MB)"
    t0 = Timer
    part = "loading"
    Set x = Dom()
    If Not x.Load(path) Then TL_ReadXml = s & ", ERROR not read: " & x.parseError.reason: Exit Function
    Spaces x
    s = s & ", loaded " & Secs(t0)
    t0 = Timer
    part = "reading"
    Set m = FromParts(x)
    s = s & ", words read " & Secs(t0) & ", " & Letters(m) & " letters; "
    TL_ReadXml = s & SameAs(ByShape(n), m)
    Exit Function
Bad:
    TL_ReadXml = s & " " & Failed("one XML file, " & part)
End Function

' Slides in the deck's own order: presentation.xml names them, its relations give their files, theirs give the notes.
Private Function FromParts(ByVal x As Object) As Object
    Dim m As Object, pt As Object, parts As Object, i As Long, sld As Object, rel As Object, rels As Object, nm As String, id As Object
    Set m = CreateObject("Scripting.Dictionary")
    Set parts = CreateObject("Scripting.Dictionary")
    For Each pt In x.selectNodes("/pkg:package/pkg:part")
        Set parts(pt.getAttribute("pkg:name")) = pt
    Next
    Set rels = RelsOf(parts, "/ppt/_rels/presentation.xml.rels")
    For Each id In parts("/ppt/presentation.xml").selectNodes(".//p:sldIdLst/p:sldId/@r:id")
        i = i + 1
        nm = "/ppt/" & rels(id.Text)
        m(CStr(i)) = WordsIn(parts(nm), False)
        For Each rel In RelNodes(parts, Replace(nm, "/slides/", "/slides/_rels/") & ".rels")
            If Right$(rel.getAttribute("Type"), 11) = "/notesSlide" Then m("n" & i) = WordsIn(parts(Replace(rel.getAttribute("Target"), "../", "/ppt/")), True)
        Next
    Next
    Set FromParts = m
End Function

Private Function RelNodes(ByVal parts As Object, ByVal nm As String) As Object
    Set RelNodes = parts(nm).selectNodes(".//*[local-name()='Relationship']")
End Function

Private Function RelsOf(ByVal parts As Object, ByVal nm As String) As Object
    Dim d As Object, r As Object
    Set d = CreateObject("Scripting.Dictionary")
    For Each r In RelNodes(parts, nm)
        d(r.getAttribute("Id")) = r.getAttribute("Target")
    Next
    Set RelsOf = d
End Function

' 4. A saved copy of the .pptx, unzipped by Windows, each slide's file read here (slides only, in the files' own order).
Public Function TL_ReadZip(ByVal folder As String) As String
    Dim t0 As Double, sh As Object, s As String, x As Object, f As String, n As Long, L As Long, want As Long, stopAt As Double, part As String
    On Error GoTo Bad
    t0 = Timer
    part = "saving"
    mDeck.SaveCopyAs folder & "\copy.pptx"
    Name folder & "\copy.pptx" As folder & "\copy.zip"
    s = "the file unzipped: saved " & Secs(t0)
    t0 = Timer
    part = "unzipping"
    MkDir folder & "\out"
    Set sh = CreateObject("Shell.Application")
    want = mDeck.Slides.Count
    sh.Namespace(CVar(folder & "\out")).CopyHere sh.Namespace(CVar(folder & "\copy.zip\ppt\slides")).Items, 4 + 16 + 1024
    stopAt = Timer + 180
    Do While SlideFiles(folder & "\out") < want And Timer < stopAt
        DoEvents
    Loop
    s = s & ", unzipped " & SlideFiles(folder & "\out") & " of " & want & " slides " & Secs(t0)
    t0 = Timer
    part = "reading"
    f = Dir$(folder & "\out\slide*.xml")
    Do While Len(f) > 0
        Set x = Dom()
        If x.Load(folder & "\out\" & f) Then
            Spaces x
            L = L + Len(WordsIn(x.documentElement, False))
            n = n + 1
        End If
        f = Dir$
    Loop
    TL_ReadZip = s & ", " & n & " read " & Secs(t0) & ", " & L & " letters"
    Exit Function
Bad:
    TL_ReadZip = s & " " & Failed("the file unzipped, " & part)
End Function

Private Function SlideFiles(ByVal folder As String) As Long
    Dim f As String
    f = Dir$(folder & "\slide*.xml")
    Do While Len(f) > 0
        SlideFiles = SlideFiles + 1
        f = Dir$
    Loop
End Function

' ---------------------------------------------------------------------
' The Word window's own scans on the deck's words: every paragraph goes into a Word document made for it, titles as Heading 1 and
' bulleted ones as list items, so the deck's window could use the same rules without a second copy of them (LD-3).
' ---------------------------------------------------------------------
Private Function PartTime(ByVal nm As String, ByVal n As Long, ByVal t0 As Double) As String
    PartTime = vbCr & "  " & nm & ": " & n & " place(s), " & Secs(t0)
End Function

Public Function TL_WordScan(ByVal arg As String) As String
    Dim t0 As Double, tAll As Double, sld As Object, sh As Object, tr As Object, d As Object, was As Object, buf() As String, how() As Byte
    Dim n As Long, i As Long, v As Variant, s As String, isT As Boolean, part As String, p As Object, one As String, nb As Long
    On Error GoTo Bad
    tAll = Timer: t0 = Timer
    part = "reading"
    ReDim buf(0 To 999): ReDim how(0 To 999)
    For Each sld In mDeck.Slides
        For Each sh In SKP_Shapes(sld)
            isT = False
            If sh.Type = 14 Then isT = (sh.PlaceholderFormat.Type = 1 Or sh.PlaceholderFormat.Type = 3)
            For Each tr In SKP_TextRanges(sh)
                nb = 0
                If Not isT Then nb = IIf(tr.ParagraphFormat.Bullet.Visible <> 0, 2, 0)
                For Each v In Split(tr.Text, vbCr)
                    If n + 1 > UBound(buf) Then ReDim Preserve buf(0 To n * 2): ReDim Preserve how(0 To n * 2)
                    buf(n) = v: how(n) = IIf(isT, 1, nb): n = n + 1
                Next
                buf(n) = "": n = n + 1                        ' a list ends with its shape
                If n + 1 > UBound(buf) Then ReDim Preserve buf(0 To n * 2): ReDim Preserve how(0 To n * 2)
            Next
        Next
    Next
    ReDim Preserve buf(0 To n - 1)
    s = PartTime("words read, with title and bullet", n, t0)
    t0 = Timer
    part = "the Word document"
    Set was = ActiveDocument
    Set d = Documents.Add(Visible:=True)
    Application.ScreenUpdating = False
    d.Content.Text = Join(buf, vbCr)
    i = 0
    For Each p In d.Paragraphs
        If i < n Then
            If how(i) = 1 Then p.Style = wdStyleHeading1
            If how(i) = 2 Then p.Style = wdStyleListBullet
        End If
        i = i + 1
    Next
    s = s & PartTime("put into a Word document, " & d.Paragraphs.Count & " paragraphs", i, t0)
    d.Activate
    part = "text rules": t0 = Timer
    s = s & PartTime(part, SKW_TtScan(d).Count, t0)
    part = "dashes, numbers and units": t0 = Timer
    one = SKW_TfScan()
    s = s & PartTime(part, SKW_TfAll().Count, t0)
    part = "lists": t0 = Timer
    s = s & PartTime(part, SKW_TeListEdits(d).Count, t0)
    part = "title case": t0 = Timer
    s = s & PartTime(part, SKW_TeHeadEdits(d).Count, t0)
    part = "capitals": t0 = Timer
    s = s & PartTime(part, SKW_TeCapitals(d).Count, t0)
    d.Close False
    Set d = Nothing
    was.Activate
    Application.ScreenUpdating = True
    TL_WordScan = "the Word window's scans on the deck's words, " & Secs(tAll) & " in all:" & s
    Exit Function
Bad:
    TL_WordScan = "the Word window's scans:" & s & vbCr & "  " & Failed(part)
    On Error Resume Next
    If Not d Is Nothing Then d.Close False
    Application.ScreenUpdating = True
End Function

' ---------------------------------------------------------------------
' One of the deck checks, by its function's name; its report is kept, not opened.
' ---------------------------------------------------------------------
Public Function TL_Check(ByVal fn As String) As String
    Dim t0 As Double, s As String
    On Error GoTo Bad
    Set SKW_Collect = New Collection
    t0 = Timer
    If fn = "SKP_DeckOverlapCheck" Then s = Application.Run(fn, "-") Else s = Application.Run(fn)
    TL_Check = Secs(t0) & "  " & Mid$(fn, 5) & ": " & Left$(Replace(s, vbCr, " / "), 140)
    Set SKW_Collect = Nothing
    Exit Function
Bad:
    TL_Check = Secs(t0) & "  " & Failed(fn)
    Set SKW_Collect = Nothing
End Function

' ---------------------------------------------------------------------
' Changing words, commenting, going to a place
' ---------------------------------------------------------------------
' Changes one stretch of a text range so that only the letters that differ are touched.
Private Sub Change(ByVal tr As Object, ByVal at As Long, ByVal was As String, ByVal now1 As String)
    Dim a As Long, z As Long, mid1 As String
    Do While a < Len(was) And a < Len(now1)
        If Mid$(was, a + 1, 1) <> Mid$(now1, a + 1, 1) Then Exit Do
        a = a + 1
    Loop
    Do While z < Len(was) - a And z < Len(now1) - a
        If Mid$(was, Len(was) - z, 1) <> Mid$(now1, Len(now1) - z, 1) Then Exit Do
        z = z + 1
    Loop
    mid1 = Mid$(now1, a + 1, Len(now1) - a - z)
    If Len(was) - a - z = 0 Then
        If Len(mid1) = 0 Then Exit Sub
        If at + a > 1 Then tr.Characters(at + a - 1, 1).InsertAfter mid1 Else tr.Characters(1, 1).InsertBefore mid1
    ElseIf Len(mid1) = 0 Then
        tr.Characters(at + a, Len(was) - a - z).Delete
    Else
        tr.Characters(at + a, Len(was) - a - z).Text = mid1
    End If
End Sub

Private Function Runs(ByVal tr As Object) As String
    Dim rn As Object, s As String
    For Each rn In tr.Runs
        s = s & "[" & rn.Text & "|" & IIf(rn.Font.Bold, "b", "-") & "|" & rn.Font.Size & "|" & Hex$(rn.Font.Color.RGB) & "|" & rn.Font.Name & "]"
    Next
    Runs = s
End Function

Private Function Sample(ByVal sld As Object, ByVal top As Single, ByVal txt As String, ByVal boldAt As Long, ByVal boldLen As Long) As Object
    Dim tb As Object
    Set tb = sld.Shapes.AddTextbox(1, 40, top, 700, 30)
    tb.TextFrame.TextRange.Text = txt
    tb.TextFrame.TextRange.Font.Size = 18
    With tb.TextFrame.TextRange.Characters(boldAt, boldLen).Font
        .Bold = -1
        .Size = 22
        .Color.RGB = RGB(192, 0, 0)
    End With
    Set Sample = tb.TextFrame
End Function

Private Function OneChange(ByVal nm As String, ByVal tf As Object, ByVal was As String, ByVal now1 As String) As String
    Dim b As String, want As String
    b = Runs(tf.TextRange)
    want = Replace(tf.TextRange.Text, was, now1, 1, 1)
    Change tf.TextRange, InStr(tf.TextRange.Text, was), was, now1
    OneChange = vbCr & "  " & nm & IIf(tf.TextRange.Text = want, ": words right", ": WORDS WRONG (" & tf.TextRange.Text & ")") & vbCr & "    before " & b & vbCr & "    after  " & Runs(tf.TextRange)
End Function

' On a new last slide, one change of each shape, with every run before and after.
Public Function TL_Change(ByVal arg As String) As String
    Dim sld As Object, s As String, tr As Object, sh As Object, g As Object, tb As Object, i As Long
    On Error GoTo Bad
    Set sld = mDeck.Slides.AddSlide(mDeck.Slides.Count + 1, mDeck.Slides(1).CustomLayout)
    s = "one change of each kind:"
    s = s & OneChange("a word inside bold", Sample(sld, 40, "Operators utilize the backup recorder", 11, 15), "utilize", "use")
    s = s & OneChange("a word half in bold", Sample(sld, 80, "Operators utilize the backup recorder", 14, 20), "utilize", "use")
    s = s & OneChange("letters added at the end of bold", Sample(sld, 120, "The kit holds a chart, a lamp and a radio", 24, 6), "lamp and", "lamp, and")
    s = s & OneChange("letters added at the start of bold", Sample(sld, 160, "The mast stands 12m above", 19, 1), "12m", "12" & ChrW(160) & "m")
    s = s & OneChange("a double word taken out beside bold", Sample(sld, 200, "The team checks the the log", 21, 3), "the the", "the")
    s = s & OneChange("a mark changed to another", Sample(sld, 240, "Passes 10-20 cover the shore", 8, 5), "10-20", "10" & ChrW(8211) & "20")
    Set tr = Sample(sld, 280, "See the tide table utilize page", 9, 10)
    tr.TextRange.Characters(9, 10).ActionSettings(1).Hyperlink.Address = "https://example.com/"
    s = s & OneChange("a word beside a link", tr, "utilize", "use") & vbCr & "    links left " & sld.Hyperlinks.Count
    Set tb = sld.Shapes.AddTable(2, 2, 40, 330, 400, 60)
    Set tr = tb.Table.Cell(1, 2).Shape.TextFrame
    tr.TextRange.Text = "Crews utilize it"
    s = s & OneChange("a table cell", tr, "utilize", "use")
    sld.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text = "Say that crews utilize it"
    s = s & OneChange("speaker notes", sld.NotesPage.Shapes.Placeholders(2).TextFrame, "utilize", "use")
    For i = 20 To mDeck.Slides.Count - 1 Step 20
        For Each sh In mDeck.Slides(i).Shapes
            If sh.HasSmartArt Then Set g = sh: Exit For
        Next
        If Not g Is Nothing Then Exit For
    Next
    If g Is Nothing Then
        s = s & vbCr & "  SmartArt: none in the deck"
    Else
        Set tr = g.SmartArt.AllNodes(1).TextFrame2.TextRange
        tr.Characters(InStr(tr.Text, "tilize"), 6).Text = "se"
        s = s & vbCr & "  SmartArt node now reads: " & g.SmartArt.AllNodes(1).TextFrame2.TextRange.Text
    End If
    TL_Change = s
    Exit Function
Bad:
    TL_Change = s & vbCr & Failed("change")
End Function

' Every "utilize" on every slide, found from the words read once, then changed: how long many changes take.
Public Function TL_ChangeAll(ByVal arg As String) As String
    Dim t0 As Double, sld As Object, sh As Object, tr As Object, n As Long, at As Long
    On Error GoTo Bad
    t0 = Timer
    For Each sld In mDeck.Slides
        For Each sh In SKP_Shapes(sld)
            For Each tr In SKP_TextRanges(sh)
                at = InStr(1, tr.Text, "utilize", vbBinaryCompare)
                If at > 0 Then Change tr, at, "utilize", "use": n = n + 1
            Next
        Next
    Next
    TL_ChangeAll = n & " changes, reading included: " & Secs(t0)
    Exit Function
Bad:
    TL_ChangeAll = Failed("many changes (" & n & " done)")
End Function

' One comment on each of the first n slides, the first one long; read back.
Public Function TL_Comments(ByVal arg As String) As String
    Dim t0 As Double, i As Long, n As Long, t As String, txt As String, how As String, c As Object, back As String
    On Error GoTo Bad
    n = CLng(arg)
    If n > mDeck.Slides.Count Then n = mDeck.Slides.Count
    For i = 1 To 60
        t = t & IIf(i > 1, vbCr, "") & i & ". was: Operators utilize the backup recorder; now: Operators use the backup recorder"
    Next
    t0 = Timer
    For i = 1 To n
        txt = IIf(i = 1, t, "Technical edit, 2 changes." & vbCr & "was: utilize; now: use" & vbCr & "was: the the; now: the")
        On Error Resume Next
        mDeck.Slides(i).Comments.Add2 10, 10, "Stationkeeper", "SK", txt, "None", "Stationkeeper"
        If Err.Number <> 0 Then
            If Len(how) = 0 Then how = "Add2 refused (" & Err.Description & "), Add used"
            Err.Clear
            mDeck.Slides(i).Comments.Add 10, 10, "Stationkeeper", "SK", txt
            If Err.Number <> 0 Then how = how & "; Add refused too (" & Err.Description & ")": Exit For
        End If
        On Error GoTo Bad
    Next
    back = Secs(t0)
    Set c = mDeck.Slides(1).Comments(mDeck.Slides(1).Comments.Count)
    TL_Comments = n & " comments: " & back & IIf(Len(how) > 0, ", " & how, ", Add2") & "; the long one " & Len(t) & " letters, kept " & Len(c.Text) & _
        ", line breaks kept " & (InStr(c.Text, vbCr) > 0 Or InStr(c.Text, vbLf) > 0 Or InStr(c.Text, Chr$(11)) > 0) & ", by " & c.Author
    Exit Function
Bad:
    TL_Comments = Failed("comments")
End Function

' Goes to a word in a body, a table cell, a group and the notes, and says what is picked after each.
Public Function TL_Show(ByVal arg As String) As String
    Dim s As String, i As Long, sh As Object, w As Object, want As Variant, t0 As Double, got As Boolean, tr As Object, r As Object, c As Object
    On Error GoTo Bad
    Set w = mDeck.Windows(1)
    w.Activate
    w.ViewType = 9                                          ' Normal
    For Each want In Array("body", "table", "group", "hidden")
        got = False
        For i = mDeck.Slides.Count To 1 Step -1
            If want <> "hidden" Or mDeck.Slides(i).SlideShowTransition.Hidden Then
                For Each sh In mDeck.Slides(i).Shapes
                    Set tr = Nothing
                    If want = "table" And sh.HasTable Then
                        Set tr = sh.Table.Cell(2, 5).Shape.TextFrame.TextRange
                    ElseIf want = "group" And sh.Type = 6 Then
                        Set tr = sh.GroupItems(1).TextFrame.TextRange
                    ElseIf (want = "body" Or want = "hidden") And sh.HasTextFrame And sh.Type = 14 Then
                        If sh.TextFrame.HasText Then Set tr = sh.TextFrame.TextRange
                    End If
                    If Not tr Is Nothing Then got = True: Exit For
                Next
            End If
            If got Then Exit For
        Next
        If got Then
            t0 = Timer
            w.View.GotoSlide i
            Set r = tr.Characters(1, 6)
            On Error Resume Next
            r.Select
            s = s & vbCr & "  " & want & ", slide " & i & ": " & Secs(t0) & IIf(Err.Number <> 0, ", Select refused (" & Err.Description & ")", "")
            Err.Clear
            s = s & ", picked type " & w.Selection.Type & " [" & w.Selection.TextRange.Text & "], wanted [" & r.Text & "], on slide " & w.View.Slide.SlideIndex
            Err.Clear
            On Error GoTo Bad
        Else
            s = s & vbCr & "  " & want & ": none in the deck"
        End If
    Next
    TL_Show = "Show:" & s
    Exit Function
Bad:
    TL_Show = "Show:" & s & vbCr & Failed("show")
End Function

Public Function TL_Save(ByVal path As String) As String
    Dim t0 As Double
    On Error GoTo Bad
    t0 = Timer
    mDeck.SaveCopyAs path
    TL_Save = "a copy saved: " & Secs(t0)
    Exit Function
Bad:
    TL_Save = Failed("save")
End Function
