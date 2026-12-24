Attribute VB_Name = "SKW_SavePart"
' =====================================================================
' Stationkeeper Tools: Save Part as a New Document (1.64.0, WM-5 of "His own macros, sorted" on
' claude/stationkeeper-technical-editing-direction.md; his card of 2026-12-23 21:20 MT, "Build all ten, in order").
'   SavePartAsNewDocument  opens a window: save the page the cursor is on, the selected text, or each Heading 1 section, as a
'              document of its own. Each is a copy of the saved file with the rest taken out of the copy, so its styles,
'              pages, headers and footers are the ones it had. The open document is never cut down or changed.
' In a part: the first heading, notes and pages keep their numbers; a cross-reference to something left out becomes plain
' words; figure and table numbers are locked, so they stay as they are.
' The window (frmSKWSavePart) calls the functions here; the tests call them too.
' =====================================================================
Option Explicit

Private mDoc As Object

Public Function SKW_SpOpen() As String
    If Documents.Count = 0 Then SKW_SpOpen = "Open a document first.": Exit Function
    Set mDoc = ActiveDocument
End Function

Private Function StillOpen() As Boolean
    Dim s As String
    On Error Resume Next
    s = mDoc.FullName
    If Err.Number = 0 Then mDoc.Activate
    StillOpen = (Err.Number = 0)
End Function

' A place inside a table moves out to the table's edge, so no table is cut in two.
Private Sub Whole(ByRef a As Long, ByRef b As Long, ByRef grew As Boolean)
    Dim r As Object, t As Object
    Set r = mDoc.Content.Duplicate
    r.SetRange a, b
    For Each t In r.Tables
        If t.Range.Start < a Then a = t.Range.Start: grew = True
        If t.Range.End > b Then b = t.Range.End: grew = True
    Next
End Sub

' The parts: each an Array(first place, last place, name). what: "page", "selection", "heads". Tells why in bad when there are none.
Public Function SKW_SpParts(ByVal what As String, ByRef bad As String, ByRef note As String) As Collection
    Dim out As New Collection, r As Object, a As Long, b As Long, grew As Boolean, p As Object, last As Long, nm As String, was As String, n As Long
    Set SKW_SpParts = out
    bad = "": note = ""
    If Not StillOpen() Then bad = "The document this window was opened for is closed. Close this window and open it again.": Exit Function
    Select Case what
        Case "page", "selection"
            Set r = mDoc.ActiveWindow.Selection.Range
            If r.StoryType <> wdMainTextStory Then bad = "Click in the body of the document first.": Exit Function
            If what = "page" Then
                nm = "page " & SKW_Page(r)
                Set r = mDoc.Bookmarks("\page").Range
            Else
                If r.End - r.Start < 2 Then bad = "Select the text to save first.": Exit Function
                nm = "selected text"
            End If
            a = r.Start: b = r.End
            Whole a, b, grew
            If grew Then note = "A table at the edge is saved whole."
            out.Add Array(a, b, nm)
        Case "heads"
            last = -1
            For Each p In mDoc.Paragraphs
                SKW_Pulse
                If p.OutlineLevel = 1 Then
                    If Len(SKW_TeOneLine(p.Range.Text)) > 0 And Not p.Range.Information(wdWithInTable) Then
                        If last >= 0 Then
                            out.Add Array(last, CLng(p.Range.Start), was)
                        ElseIf p.Range.Start > 0 Then
                            note = "What comes before the first heading is not saved."
                        End If
                        last = p.Range.Start
                        n = n + 1
                        was = Format$(n, "00") & " " & FileWords(SKW_TeOneLine(p.Range.Text))
                    End If
                End If
            Next
            If last < 0 Then bad = "This document has no Heading 1.": Exit Function
            out.Add Array(last, CLng(mDoc.Content.End), was)
    End Select
End Function

Private Function FileWords(ByVal s As String) As String
    Dim v As Variant
    For Each v In Array("\", "/", ":", "*", "?", """", "<", ">", "|", vbTab)
        s = Replace(s, v, " ")
    Next
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    s = Trim$(Left$(Trim$(s), 60))
    Do While Right$(s, 1) = "."
        s = Trim$(Left$(s, Len(s) - 1))
    Loop
    FileWords = s
End Function

Private Function Ready() As String
    If Len(mDoc.Path) = 0 Or Not mDoc.Saved Then Ready = "Save the document first. The new document is made from the saved file.": Exit Function
    If LCase$(Left$(mDoc.Path, 4)) = "http" Then Ready = "This document is open from SharePoint or OneDrive. Save it to a folder on this PC first."
End Function

Public Function SKW_SpHead(ByVal what As String) As String
    Dim c As Collection, bad As String, note As String, s As String
    Set c = SKW_SpParts(what, bad, note)
    If Len(bad) > 0 Then SKW_SpHead = bad: Exit Function
    s = Ready()
    If Len(s) > 0 Then SKW_SpHead = s: Exit Function
    If what = "heads" Then
        s = "Will save " & c.Count & IIf(c.Count = 1, " document, one for each Heading 1 section, in a new folder beside this one.", " documents, one for each Heading 1 section, in a new folder beside this one.")
    Else
        s = "Will save " & c(1)(2) & " as a new document beside this one."
    End If
    SKW_SpHead = s & IIf(Len(note) > 0, " " & note, "")
End Function

Public Function SKW_SpCan(ByVal what As String) As Boolean
    Dim bad As String, note As String, n As Long
    n = SKW_SpParts(what, bad, note).Count
    SKW_SpCan = n > 0 And Len(bad) = 0 And Len(Ready()) = 0
End Function

' ---------------------------------------------------------------------
' Saving
' ---------------------------------------------------------------------
Public Function SKW_SpSave(ByVal what As String) As String
    Dim c As Collection, bad As String, note As String, fso As Object, folder As String, base As String, ext As String, target As String
    Dim v As Variant, n As Long, d As Object, done As Long, look As String, s As String, msg As String
    Set c = SKW_SpParts(what, bad, note)
    If Len(bad) = 0 Then bad = Ready()
    If Len(bad) > 0 Then SKW_SpSave = bad: Exit Function
    On Error GoTo Fail
    Set fso = CreateObject("Scripting.FileSystemObject")
    ext = SKW_Ext(mDoc.Name)
    base = mDoc.Path & "\" & SKW_Stem(mDoc.Name)
    If what = "heads" Then
        folder = base & " (sections)"
        n = 1
        Do While fso.FolderExists(folder)
            n = n + 1
            folder = base & " (sections " & n & ")"
        Loop
        fso.CreateFolder folder
    End If
    SKW_ProgressTitle "Save Part as a New Document"
    For Each v In c
        If what = "heads" Then
            target = folder & "\" & v(2) & ext
        Else
            target = base & " (" & v(2) & ")" & ext
            n = 1
            Do While fso.FileExists(target)
                n = n + 1
                target = base & " (" & v(2) & " " & n & ")" & ext
            Loop
        End If
        SKW_Status "Saving " & v(2) & "..."
        fso.CopyFile mDoc.FullName, target, False
        Set d = Documents.Open(FileName:=target, AddToRecentFiles:=False, Visible:=(what <> "heads"))
        s = Cut(d, v(0), v(1))
        If Len(s) > 0 And InStr(look, s) = 0 Then look = look & " " & s
        d.Save
        If what = "heads" Then d.Close SaveChanges:=0
        Set d = Nothing
        done = done + 1
    Next
    SKW_ProgressDone
    Application.StatusBar = False
    If what = "heads" Then
        SKW_SpSave = "Saved " & done & IIf(done = 1, " document", " documents") & " in " & Mid$(folder, InStrRev(folder, "\") + 1) & "."
    Else
        SKW_SpSave = "Saved as " & Mid$(target, InStrRev(target, "\") + 1) & ", open now."
    End If
    SKW_SpSave = SKW_SpSave & look & " Your document is not changed."
    Exit Function
Fail:
    msg = Err.Description
    Resume Give
Give:
    On Error Resume Next
    If Not d Is Nothing Then d.Close SaveChanges:=0
    If Len(target) > 0 Then fso.DeleteFile target, True
    SKW_ProgressDone
    Application.StatusBar = False
    SKW_SpSave = "Word stopped (" & msg & ")." & IIf(done > 0, " " & done & IIf(done = 1, " document was", " documents were") & " saved before that.", "") & " Your document is not changed."
End Function

Private Function PartOf(ByVal sec As Object, ByVal k As Long) As Object
    If k <= 3 Then Set PartOf = sec.Headers(k) Else Set PartOf = sec.Footers(k - 3)
End Function

' Everything but the places from a to b goes from the copy d. Returns what to look at, or "".
Private Function Cut(ByVal d As Object, ByVal a As Long, ByVal b As Long) As String
    Dim r As Object, i As Long, last As Long, pg As Long, notesN As Long, endsN As Long, hv As Long, p As Object, lf As Object, k As Long, x As Object, first As Long
    Dim f As Object, st As Object, bm As String, was As Boolean, hls As Object, tail As Long
    d.TrackRevisions = False
    ' ---- what the part shows now, to keep
    Set r = d.Content.Duplicate
    r.SetRange a, a
    pg = Val(r.Information(wdActiveEndAdjustedPageNumber))
    first = r.Sections(1).Index
    Set p = r.Paragraphs(1)
    If p.Range.ListFormat.ListType <> wdListNoNumbering Then hv = p.Range.ListFormat.ListValue
    r.SetRange 0, a
    If a > 0 Then notesN = r.Footnotes.Count: endsN = r.Endnotes.Count
    r.SetRange b - 1, b
    i = r.Sections(1).Index
    last = d.Sections.Count
    ' ---- the first section kept holds its own headers, whatever they were linked to
    If first > 1 Then
        For k = 1 To 6
            Set x = PartOf(d.Sections(first), k)
            If Linked(x) Then x.LinkToPrevious = False
        Next
    End If
    ' ---- after it. Word keeps the last section's pages, so when the part ends sooner the last section takes the part's.
    If b < d.Content.End Then
        tail = d.Content.End - 1
        r.SetRange b, tail
        If i < last Then
            Cut = LikeSection(d.Sections(i), d.Sections(last))
            r.SetRange b, d.Content.End - 1
        End If
        If r.End > r.Start Then r.Delete
        ' the break or the empty paragraph left at the end
        Set r = d.Content.Duplicate
        r.SetRange b - 1, b
        If r.Text = Chr$(12) Then
            r.Delete
        ElseIf d.Content.End = b + 1 Then                  ' Word needs a paragraph at the end: as small as it can be
            r.SetRange b, b + 1
            r.ParagraphFormat.SpaceBefore = 0
            r.ParagraphFormat.SpaceAfter = 0
            r.Font.Size = 1
        End If
    End If
    ' ---- before it
    If a > 0 Then
        r.SetRange 0, a
        r.Delete
    End If
    ' ---- the numbers it had
    On Error Resume Next
    If hv > 0 Then
        Set lf = d.Paragraphs(1).Range.ListFormat
        If lf.ListValue <> hv Then lf.ListTemplate.ListLevels(lf.ListLevelNumber).StartAt = hv
        If lf.ListValue <> hv Then Cut = Trim$(Cut & " Check the first heading's number.")
    End If
    If notesN > 0 Then d.Footnotes.StartingNumber = notesN + 1
    If endsN > 0 Then d.Endnotes.StartingNumber = endsN + 1
    If pg > 1 Then
        With d.Sections(1).Footers(1).PageNumbers
            .RestartNumberingAtSection = True
            .StartingNumber = pg
        End With
    End If
    ' ---- references to what is not here become words; figure and table numbers are locked
    was = d.Bookmarks.ShowHidden
    d.Bookmarks.ShowHidden = True
    For Each st In SKW_Stories(d)
        For i = st.Fields.Count To 1 Step -1
            Set f = st.Fields(i)
            Select Case f.Type
                Case wdFieldRef, wdFieldPageRef, wdFieldNoteRef
                    bm = SKW_FieldBookmark(f)
                    If Len(bm) > 0 Then
                        If Not d.Bookmarks.Exists(bm) Then f.Unlink
                    End If
                Case wdFieldSequence: f.Locked = True
            End Select
        Next
    Next
    For i = d.Hyperlinks.Count To 1 Step -1
        Set hls = d.Hyperlinks(i)
        If Len(hls.Address) = 0 And Len(hls.SubAddress) > 0 Then
            If Not d.Bookmarks.Exists(hls.SubAddress) Then hls.Delete
        End If
    Next
    d.Bookmarks.ShowHidden = was
End Function

Private Function Linked(ByVal x As Object) As Boolean
    On Error Resume Next
    Linked = x.LinkToPrevious
End Function

' Section y takes section x's paper, margins, columns, page numbers and headers and footers. Returns what to look at, or "".
Private Function LikeSection(ByVal x As Object, ByVal y As Object) As String
    Dim k As Long, a As Object, b As Object, m As Object, n As Object, v As Variant, t As String
    Set a = x.PageSetup: Set b = y.PageSetup
    If b.Orientation <> a.Orientation Then b.Orientation = a.Orientation
    For Each v In Array("PageWidth", "PageHeight", "TopMargin", "BottomMargin", "LeftMargin", "RightMargin", "Gutter", "HeaderDistance", "FooterDistance", "DifferentFirstPageHeaderFooter", "VerticalAlignment")
        CallByName b, CStr(v), VbLet, CallByName(a, CStr(v), VbGet)
    Next
    If b.TextColumns.Count <> a.TextColumns.Count Then b.TextColumns.SetCount a.TextColumns.Count
    b.LineNumbering.Active = a.LineNumbering.Active
    For k = 1 To 6
        Set m = PartOf(x, k): Set n = PartOf(y, k)
        If n.LinkToPrevious Then n.LinkToPrevious = False
        t = SKW_HfFill(n, m)
        If Len(t) > 0 And Len(LikeSection) = 0 Then LikeSection = "Check its headers and footers: one " & t & "."
    Next
    With y.Footers(1).PageNumbers
        .NumberStyle = x.Footers(1).PageNumbers.NumberStyle
        .RestartNumberingAtSection = x.Footers(1).PageNumbers.RestartNumberingAtSection
        If .RestartNumberingAtSection Then .StartingNumber = x.Footers(1).PageNumbers.StartingNumber
    End With
End Function

' ---------------------------------------------------------------------
' The tool
' ---------------------------------------------------------------------

' Saves part of the open document as a new document: the page the cursor is on, the selected text, or each Heading 1 section in a folder of its own. Styles, pages, headers, footers and numbers stay as they were. The open document is never cut down.
Public Sub SavePartAsNewDocument()
    Dim msg As String
    If Documents.Count = 0 Then SKW_Say "Open a document first.": Exit Sub
    If SKW_IsQuiet() Then Exit Sub
    msg = SKW_SpOpen()
    If Len(msg) > 0 Then SKW_Say msg: Exit Sub
    frmSKWSavePart.Show vbModeless
End Sub
