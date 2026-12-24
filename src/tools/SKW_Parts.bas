Attribute VB_Name = "SKW_Parts"
' =====================================================================
' Stationkeeper Tools: Quick Parts (1.66.0, open item 269, QP-6).
'   QuickParts    opens a window beside the document: the effort's Quick Parts with a search, put in at the cursor; the
'                 selection saved as a new one, or in place of one; and the ones in this document that have changed since they
'                 were put in, updated one, some or all.
' What is saved goes to the effort only, never to the Global ones (his rule 2026-12-20: "Can it be strictly about the effort
' lists maybe?"): a Word file and a line in the effort's Stationkeeper Data folder, which the app takes in (partcapture.py).
' A document is only updated when it is on the effort's template, checked two ways (SKW_OnTemplate; his rule 2026-12-23
' 22:17 MT). A table takes the new look and keeps its words; a header, footer, cover or marking is replaced whole, with
' its fill-in boxes filled in again.
' The window (frmSKWParts) calls the functions here; the tests call them too.
' =====================================================================
Option Explicit

Public SKW_TestParts As String           ' tests: the template file that holds the Quick Parts

Private Const PARTS_DIR As String = "Quick Parts from Word"

Private mAddIn As String

' The effort's Quick Parts: find one and put it in, save the selection as one, or replace one from the selection, for this effort only. Lists the ones in this document that are out of date and updates those you pick, when the document is on the effort's template.
Public Sub QuickParts()
    If SKW_IsQuiet() Then Exit Sub
    If Documents.Count = 0 Then SKW_Say "Open a document first.": Exit Sub
    frmSKWParts.Show vbModeless
End Sub

' ---------------------------------------------------------------------
' The list
' ---------------------------------------------------------------------
' The Quick Parts that hold every word of find in their name, category, kind or first words.
Public Function SKW_PartList(ByVal find As String) As Collection
    Dim z As Object, w As Variant, hay As String, ok As Boolean
    Set SKW_PartList = New Collection
    For Each z In SKW_DesignRows("quick_parts")
        hay = LCase$(z("name") & " " & z("category") & " " & z("kind") & " " & z("words"))
        ok = True
        For Each w In Split(LCase$(Trim$(find)), " ")
            If Len(w) > 0 Then If InStr(hay, w) = 0 Then ok = False
        Next
        If ok Then SKW_PartList.Add z
    Next
End Function

Public Function SKW_PartOf(ByVal part As String) As Object
    Dim z As Object
    For Each z In SKW_DesignRows("quick_parts")
        If LCase$(z("part")) = LCase$(part) Then Set SKW_PartOf = z: Exit Function
    Next
End Function

Private Function NameTaken(ByVal nm As String) As Boolean
    Dim z As Object
    For Each z In SKW_DesignRows("quick_parts")
        If StrComp(z("name"), nm, vbTextCompare) = 0 Then NameTaken = True: Exit Function
    Next
End Function

' ---------------------------------------------------------------------
' The effort's template, loaded while its Quick Parts are read
' ---------------------------------------------------------------------
' A copy is loaded, so the app can still write its own file while Word is open.
Private Function PartsTemplate(ByRef why As String) As Object
    Dim fso As Object, src As String, dst As String, t As Object
    src = SKW_TestParts
    If Len(src) = 0 Then src = SKW_Effort()("template")
    If Len(src) = 0 Then why = "The linked effort has no Word template yet. Make one in Stationkeeper first.": Exit Function
    On Error GoTo Fail
    Set fso = CreateObject("Scripting.FileSystemObject")
    dst = fso.GetSpecialFolder(2) & "\Stationkeeper parts " & Format$(Now, "yyyymmddhhnnss") & ".dotx"
    fso.CopyFile src, dst, True
    AddIns.Add FileName:=dst, Install:=True
    mAddIn = dst
    For Each t In Templates
        If LCase$(t.FullName) = LCase$(dst) Then Set PartsTemplate = t: Exit Function
    Next
    why = "Word could not load the effort's template."
    Exit Function
Fail:
    why = "Word could not load the effort's template (" & Err.Description & ")."
End Function

Private Sub LetGo()
    Dim a As Object
    If Len(mAddIn) = 0 Then Exit Sub
    On Error Resume Next
    For Each a In AddIns
        If LCase$(a.Path & "\" & a.Name) = LCase$(mAddIn) Then a.Delete: Exit For
    Next
    CreateObject("Scripting.FileSystemObject").DeleteFile mAddIn, True
    mAddIn = ""
End Sub

Private Function BlockOf(ByVal t As Object, ByVal nm As String) As Object
    Dim i As Long
    For i = 1 To t.BuildingBlockEntries.Count
        If StrComp(t.BuildingBlockEntries(i).Name, nm, vbTextCompare) = 0 Then Set BlockOf = t.BuildingBlockEntries(i): Exit Function
    Next
End Function

' A name is used once in a document, and Word moves it to the newest place. So the places that have this one get another name first.
Private Sub FreeMarks(ByVal d As Object, ByVal z As Object)
    Dim nm As String, r As Object, sh As Boolean
    nm = "_SKP_" & z("part") & "_" & z("look")
    sh = d.Bookmarks.ShowHidden
    d.Bookmarks.ShowHidden = True
    If d.Bookmarks.Exists(nm) Then
        Set r = d.Bookmarks(nm).Range
        SKW_PutPartMark d, r, z("part"), z("look")
        d.Bookmarks(nm).Delete
    End If
    d.Bookmarks.ShowHidden = sh
End Sub

' After a part went in at r: it says which one it is, whatever Word did with the name it came with.
Private Sub SaysWhich(ByVal d As Object, ByVal r As Object, ByVal z As Object)
    Dim p As String, k As String, x As Object
    If SKW_MarkIn(d, r, p, k) Then If p = LCase$(z("part")) And k = LCase$(z("look")) Then Exit Sub
    Set x = r.Duplicate
    If z("kind") = "Table" Then
        If r.Tables.Count = 0 Then Exit Sub
        Set x = r.Tables(1).Range.Cells(1).Range
        x.Collapse wdCollapseStart
    End If
    SKW_PutPartMark d, x, z("part"), z("look")
End Sub

' Puts a Quick Part in at the cursor. Returns what to say.
Public Function SKW_PartInsert(ByVal part As String) As String
    Dim d As Object, z As Object, t As Object, b As Object, r As Object, why As String, msg As String
    If Documents.Count = 0 Then SKW_PartInsert = "Open a document first.": Exit Function
    Set d = ActiveDocument
    Set z = SKW_PartOf(part)
    If z Is Nothing Then SKW_PartInsert = "Pick a Quick Part first.": Exit Function
    If d.ProtectionType <> wdNoProtection Then SKW_PartInsert = "This document is protected. Nothing was changed.": Exit Function
    msg = SKW_Begin("Insert Quick Part", True)
    If Len(msg) > 0 Then SKW_PartInsert = msg: Exit Function
    On Error GoTo Fail
    Set t = PartsTemplate(why)
    If Not t Is Nothing Then Set b = BlockOf(t, z("name"))
    If b Is Nothing Then
        LetGo
        SKW_Finish
        SKW_PartInsert = IIf(Len(why) > 0, why, z("name") & " is not in the effort's template. Open the effort in Stationkeeper, then try again.")
        Exit Function
    End If
    SKW_UndoMark d
    FreeMarks d, z
    Set r = Selection.Range.Duplicate
    r.Collapse wdCollapseStart                      ' selected words are never typed over
    Set r = b.Insert(r, True)
    SaysWhich d, r, z
    LetGo
    SKW_Finish
    SKW_PartInsert = "Put in: " & z("name") & ". One Ctrl+Z takes it out."
    Exit Function
Fail:
    msg = Err.Description
    LetGo
    SKW_Finish
    SKW_PutBack d
    SKW_PartInsert = "Stopped: " & msg & ". The document was put back as it was."
End Function

' ---------------------------------------------------------------------
' Out of date in this document
' ---------------------------------------------------------------------
' Every placed part whose Quick Part has changed since: a Collection of Dictionaries (mark, name, kind, part, page, words).
' why: this document takes no updates. gone: how many are of a Quick Part the effort no longer has.
Public Function SKW_PartsOld(ByVal d As Object, ByRef why As String, ByRef gone As Long) As Collection
    Dim out As New Collection, st As Object, b As Object, z As Object, x As Object, p As String, k As String, sh As Boolean, seen As Object
    Set SKW_PartsOld = out
    why = "": gone = 0
    If Not SKW_OnTemplate(d, why) Then Exit Function
    Set seen = CreateObject("Scripting.Dictionary")
    sh = d.Bookmarks.ShowHidden
    d.Bookmarks.ShowHidden = True
    For Each st In SKW_Stories(d)
        For Each b In st.Bookmarks
            If SKW_PartMark(b.Name, p, k) And Not seen.Exists(LCase$(b.Name)) Then
                seen(LCase$(b.Name)) = True
                Set z = SKW_PartOf(p)
                If z Is Nothing Then
                    gone = gone + 1
                ElseIf LCase$(z("look")) <> k Then
                    Set x = CreateObject("Scripting.Dictionary")
                    x("mark") = b.Name: x("name") = z("name"): x("kind") = z("kind"): x("part") = p
                    x("page") = IIf(st.StoryType = wdMainTextStory, "Page " & SKW_Page(b.Range), SKW_StoryName(st.StoryType) & ", section " & b.Range.Sections(1).Index)
                    x("words") = SKW_Excerpt(b.Range.Paragraphs(1).Range.Text, 50)
                    out.Add x
                End If
            End If
        Next
    Next
    d.Bookmarks.ShowHidden = sh
End Function

Private Function MarkRange(ByVal d As Object, ByVal nm As String) As Object
    Dim sh As Boolean, st As Object, b As Object
    sh = d.Bookmarks.ShowHidden
    d.Bookmarks.ShowHidden = True
    For Each st In SKW_Stories(d)
        For Each b In st.Bookmarks
            If LCase$(b.Name) = LCase$(nm) Then Set MarkRange = b.Range: Exit For
        Next
        If Not MarkRange Is Nothing Then Exit For
    Next
    d.Bookmarks.ShowHidden = sh
End Function

' The old name can outlive what it stood on.
Private Sub DropMark(ByVal d As Object, ByVal nm As String)
    Dim sh As Boolean
    sh = d.Bookmarks.ShowHidden
    d.Bookmarks.ShowHidden = True
    If d.Bookmarks.Exists(nm) Then d.Bookmarks(nm).Delete
    d.Bookmarks.ShowHidden = sh
End Sub

' Shows one in the document. False when it is gone.
Public Function SKW_PartShow(ByVal d As Object, ByVal nm As String) As Boolean
    Dim r As Object
    Set r = MarkRange(d, nm)
    If r Is Nothing Then Exit Function
    On Error Resume Next
    d.Activate
    r.Select
    d.ActiveWindow.ScrollIntoView r, True
    SKW_PartShow = True
End Function

' The words in the fill-in boxes (content controls) of a range, by tag or title.
Private Function BoxWords(ByVal r As Object) As Object
    Dim c As Object, k As String, had As Object
    Set had = CreateObject("Scripting.Dictionary")
    For Each c In r.ContentControls
        k = c.Tag & "|" & c.Title
        If k <> "|" And Not c.ShowingPlaceholderText And (c.Type = 0 Or c.Type = 1 Or c.Type = 6) Then
            If Not had.Exists(k) Then had(k) = c.Range.Text
        End If
    Next
    Set BoxWords = had
End Function

Private Sub FillBoxes(ByVal r As Object, ByVal had As Object)
    Dim c As Object, k As String, was As Boolean
    For Each c In r.ContentControls
        k = c.Tag & "|" & c.Title
        If had.Exists(k) Then
            If c.Type = 0 Or c.Type = 1 Or c.Type = 6 Then
                was = c.LockContents
                c.LockContents = False
                If c.Range.Text <> had(k) Then c.Range.Text = had(k)
                c.LockContents = was
            End If
        End If
    Next
End Sub

' Updates one. Returns "" or why it was left.
Private Function UpdateOne(ByVal d As Object, ByVal nm As String, ByVal t As Object, ByVal missing As Object) As String
    Dim r As Object, p As String, k As String, z As Object, g As Object, rd As Object, b As Object, had As Object, note As String, n As Long, tail As Object
    SKW_PartMark nm, p, k
    Set r = MarkRange(d, nm)
    Set z = SKW_PartOf(p)
    If r Is Nothing Or z Is Nothing Then UpdateOne = "It is not there any more": Exit Function
    If z("kind") = "Table" Then
        Set g = SKW_DesignOf(p)
        If g Is Nothing Or r.Tables.Count = 0 Then UpdateOne = "Its table can't be read": Exit Function
        Set rd = SKW_TableRead(r.Tables(1))
        If rd("n") = 0 Then UpdateOne = "Its table can't be read": Exit Function
        If rd("first") = "" Then UpdateOne = "Its first row could be a caption or a header: use Fix This Table on it": Exit Function
        n = rd("heads")
        If n = 0 Then n = SKW_DesignHeads(g)
        SKW_TableApply d, r.Tables(1), rd, g, rd("first"), n, True, missing, note
        Exit Function
    End If
    If t Is Nothing Then UpdateOne = "The effort's template could not be loaded": Exit Function
    Set b = BlockOf(t, z("name"))
    If b Is Nothing Then UpdateOne = "It is not in the effort's template": Exit Function
    If r.End <= r.Start Then UpdateOne = "Nothing of it is left here": Exit Function
    If r.Sections.Count > 1 Or InStr(r.Text, Chr$(12)) > 0 Then UpdateOne = "It holds a page or section break: put the new one in by hand": Exit Function
    Set had = BoxWords(r)
    FreeMarks d, z
    Set r = b.Insert(r, True)
    DropMark d, nm
    ' In a header or footer a Quick Part often brings one empty paragraph after it.
    If r.StoryType <> wdMainTextStory Then
        Set tail = r.Duplicate
        tail.WholeStory
        n = tail.Paragraphs.Count
        If n > 1 Then
            If Len(tail.Paragraphs(n).Range.Text) <= 1 And tail.Paragraphs(n).Range.Start >= r.End - 1 Then
                Set tail = tail.Paragraphs(n - 1).Range
                tail.SetRange tail.End - 1, tail.End
                tail.Delete
            End If
        End If
    End If
    SaysWhich d, r, z
    FillBoxes r, had
End Function

' Updates the ones named (marks, one a line). Returns what it did in words.
Public Function SKW_PartsUpdate(ByVal d As Object, ByVal marks As String) As String
    Dim v As Variant, why As String, msg As String, t As Object, missing As Object, n As Long, nLeft As Long, left_ As String, track As Boolean, one As String, tw As String
    If Not SKW_OnTemplate(d, why) Then SKW_PartsUpdate = why & " Nothing was changed.": Exit Function
    If d.ProtectionType <> wdNoProtection Then SKW_PartsUpdate = "This document is protected. Nothing was changed.": Exit Function
    If Len(marks) = 0 Then SKW_PartsUpdate = "Tick the ones to update first.": Exit Function
    msg = SKW_Begin("Update Quick Parts", True)
    If Len(msg) > 0 Then SKW_PartsUpdate = msg: Exit Function
    Set missing = CreateObject("Scripting.Dictionary")
    track = d.TrackRevisions
    SKW_UndoMark d
    On Error GoTo Fail
    d.TrackRevisions = False
    Set t = PartsTemplate(tw)
    SKW_Steps UBound(Split(marks, vbLf)) + 1, "Quick Part"
    For Each v In Split(marks, vbLf)
        SKW_Step
        one = UpdateOne(d, CStr(v), t, missing)
        If Len(one) = 0 Then
            n = n + 1
        Else
            nLeft = nLeft + 1
            If InStr(left_, one) = 0 Then left_ = left_ & IIf(Len(left_) > 0, "; ", "") & one
        End If
    Next
    SKW_UpdateNumbers d
    d.TrackRevisions = track
    LetGo
    On Error GoTo 0
    SKW_Finish
    SKW_PartsUpdate = n & IIf(n = 1, " Quick Part", " Quick Parts") & " updated." & IIf(nLeft > 0, " " & nLeft & " left: " & left_ & ".", "") & IIf(n > 0, " One Ctrl+Z undoes it.", "")
    Exit Function
Fail:
    msg = Err.Description
    On Error Resume Next
    d.TrackRevisions = track
    LetGo
    On Error GoTo 0
    SKW_Finish
    SKW_PutBack d
    SKW_PartsUpdate = "Stopped: " & msg & ". The document was put back as it was."
End Function

' ---------------------------------------------------------------------
' The selection as a Quick Part, for the effort
' ---------------------------------------------------------------------
' The selection, out to whole paragraphs and whole tables, so nothing is cut off. why: it can't be saved.
Private Function WholeSelection(ByRef why As String) As Object
    Dim r As Object, x As Object, a As Long, b As Long, t As Object
    Set r = Selection.Range.Duplicate
    If r.End <= r.Start Then why = "Select what the Quick Part should hold first.": Exit Function
    a = r.Paragraphs(1).Range.Start
    b = r.Paragraphs(r.Paragraphs.Count).Range.End
    For Each t In r.Tables
        If t.Range.Start < a Then a = t.Range.Start
        If t.Range.End > b Then b = t.Range.End
    Next
    Set x = r.Duplicate
    x.SetRange a, b
    If x.Revisions.Count > 0 Then why = "The selection has tracked changes. Accept or reject them first.": Exit Function
    If x.Comments.Count > 0 Then why = "The selection has comments. Take them out first.": Exit Function
    Set WholeSelection = x
End Function

Private Function KindOfRange(ByVal r As Object) As String
    Select Case r.StoryType
        Case wdEvenPagesHeaderStory, wdPrimaryHeaderStory, wdFirstPageHeaderStory: KindOfRange = "Header"
        Case wdEvenPagesFooterStory, wdPrimaryFooterStory, wdFirstPageFooterStory: KindOfRange = "Footer"
        Case Else
            KindOfRange = "Text"
            If r.Tables.Count > 0 Then If r.Tables(1).Range.Start <= r.Start Then KindOfRange = "Table"
    End Select
End Function

' A file name from a part's name, not used yet in the folder.
Private Function FileFor(ByVal fso As Object, ByVal folder As String, ByVal nm As String) As String
    Dim i As Long, s As String, c As String, n As Long
    For i = 1 To Len(nm)
        c = Mid$(nm, i, 1)
        If c Like "[A-Za-z0-9 _-]" Then s = s & c Else s = s & "_"
    Next
    s = Trim$(Left$(s, 60)) & " " & Format$(Now, "yyyymmdd hhnnss")
    FileFor = s & ".docx"
    n = 1
    Do While fso.FileExists(folder & "\" & FileFor)
        n = n + 1
        FileFor = s & " " & n & ".docx"
    Loop
End Function

' Saves the selection for the effort: a new Quick Part, or in place of part. Returns what to say; ok: it was saved.
Public Function SKW_PartSave(ByVal nm As String, ByVal category As String, ByVal part As String, ByRef ok As Boolean) As String
    Dim r As Object, why As String, folder As String, fso As Object, f As String, z As Object, e As Object
    ok = False
    If Documents.Count = 0 Then SKW_PartSave = "Open a document first.": Exit Function
    nm = Trim$(nm)
    If Len(part) > 0 Then
        Set z = SKW_PartOf(part)
        If z Is Nothing Then SKW_PartSave = "Pick the Quick Part to replace first.": Exit Function
        nm = z("name")
    Else
        If Len(nm) = 0 Then SKW_PartSave = "Type a name for it first.": Exit Function
        If Len(nm) > 80 Then SKW_PartSave = "That name is too long. Keep it to 80 characters.": Exit Function
        If NameTaken(nm) Then SKW_PartSave = "The effort has a Quick Part named " & nm & ". Give this one another name, or pick that one in the list and press Replace From Selection.": Exit Function
    End If
    Set r = WholeSelection(why)
    If r Is Nothing Then SKW_PartSave = why: Exit Function
    folder = SKW_CapFolder()
    If Len(folder) = 0 Then SKW_PartSave = "This document is not in a Stationkeeper effort's folder, and no effort is linked, so there is nowhere to keep it. Nothing was saved.": Exit Function
    If Len(part) > 0 Then
        Set e = SKW_Effort()
        If Len(e("dataDir")) > 0 And LCase$(e("dataDir")) <> LCase$(folder) Then SKW_PartSave = "This document is in another effort's folder than the one linked. Link that effort first. Nothing was saved.": Exit Function
    End If
    On Error GoTo Fail
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(folder & "\" & PARTS_DIR) Then fso.CreateFolder folder & "\" & PARTS_DIR
    f = FileFor(fso, folder & "\" & PARTS_DIR, nm)
    r.ExportFragment folder & "\" & PARTS_DIR & "\" & f, wdFormatXMLDocument
    On Error GoTo 0
    why = SKW_CapPart(nm, Trim$(category), KindOfRange(r), part, f)
    If Len(why) > 0 Then SKW_PartSave = why: Exit Function
    ok = True
    SKW_PartSave = IIf(Len(part) > 0, "Saved in place of " & nm, "Saved: " & nm) & ", for this effort only. The Stationkeeper app takes it in when the effort is open there, marked Added from Macro; then it is in this list."
    Exit Function
Fail:
    SKW_PartSave = "It could not be saved (" & Err.Description & "). Nothing was changed."
End Function
