Attribute VB_Name = "SKW_ListRef"
' =====================================================================
' Stationkeeper Tools: list numbering and cross-reference numbers (1.65.0, WM-6 of "His own macros, sorted" on
' claude/stationkeeper-technical-editing-direction.md; his card of 2026-12-23 21:20 MT, "Build all ten, in order").
'   RestartListNumbering      opens a window: start the numbered list again at the paragraph the cursor is in, or start the
'                             first numbered list after every heading of a level again; and put a number inside a line of
'                             text, such as (a), that counts by itself.
'   CrossReferenceNumberOnly  takes the word Figure or Table off cross-references, so "Figure 3" reads "3". They stay
'                             cross-references and follow the caption's number. The selection's, or all when nothing is selected.
' Each says how many before it changes anything, and one Undo puts it back.
' The window (frmSKWListNum) calls the functions here; the tests call them too.
' =====================================================================
Option Explicit

Private mDoc As Object

' ---------------------------------------------------------------------
' Restart List Numbering
' ---------------------------------------------------------------------
Public Function SKW_LnOpen() As String
    If Documents.Count = 0 Then SKW_LnOpen = "Open a document first.": Exit Function
    Set mDoc = ActiveDocument
    If mDoc.ProtectionType <> wdNoProtection Then SKW_LnOpen = "This document is protected, so its lists cannot be changed. Take the protection off (Review, Restrict Editing) and try again."
End Function

Private Function StillOpen() As Boolean
    Dim s As String
    On Error Resume Next
    s = mDoc.FullName
    If Err.Number = 0 Then mDoc.Activate
    StillOpen = (Err.Number = 0)
End Function

Private Function Numbered(ByVal p As Object) As Boolean
    Select Case p.Range.ListFormat.ListType
        Case wdListSimpleNumbering, wdListOutlineNumbering, wdListMixedNumbering: Numbered = (p.OutlineLevel = wdOutlineLevelBodyText)
    End Select
End Function

Private Function StartOf(ByVal p As Object) As Long
    StartOf = 1
    On Error Resume Next
    StartOf = p.Range.ListFormat.ListTemplate.ListLevels(p.Range.ListFormat.ListLevelNumber).StartAt
End Function

' The places in the document (paragraph numbers) where a list would start again. where: "here", or a heading level as "1" to "9".
Private Function Targets(ByVal where As String, ByRef bad As String, ByRef heads As Long) As Collection
    Dim out As New Collection, p As Object, i As Long, open1 As Boolean, lev As Long, r As Object
    Set Targets = out
    If where = "here" Then
        Set r = mDoc.ActiveWindow.Selection.Range
        If r.StoryType <> wdMainTextStory Then bad = "Click in a numbered paragraph in the body first.": Exit Function
        If Not Numbered(r.Paragraphs(1)) Then bad = "The cursor is not in a numbered list. Click in the paragraph that should start again.": Exit Function
        If r.Paragraphs(1).Range.ListFormat.ListValue = StartOf(r.Paragraphs(1)) Then bad = "The numbering starts at this paragraph already.": Exit Function
        i = r.Paragraphs(1).Range.Start
        out.Add i
        Exit Function
    End If
    lev = Val(where)
    For Each p In mDoc.Paragraphs
        SKW_Pulse
        If p.OutlineLevel = lev Then
            If Len(SKW_TeOneLine(p.Range.Text)) > 0 Then open1 = True: heads = heads + 1
        ElseIf open1 And p.OutlineLevel = wdOutlineLevelBodyText Then
            If Numbered(p) Then
                If p.Range.ListFormat.ListLevelNumber = 1 Then
                    If p.Range.ListFormat.ListValue <> StartOf(p) Then out.Add CLng(p.Range.Start)
                    open1 = False
                End If
            End If
        End If
    Next
    If heads = 0 Then
        bad = "This document has no headings of level " & lev & "."
    ElseIf out.Count = 0 Then
        bad = "The first numbered list after each heading of level " & lev & " starts again already, or there is none."
    End If
End Function

Public Function SKW_LnHead(ByVal where As String) As String
    Dim bad As String, heads As Long, c As Collection, p As Object
    If Not StillOpen() Then SKW_LnHead = "The document this window was opened for is closed. Close this window and open it again.": Exit Function
    Set c = Targets(where, bad, heads)
    If Len(bad) > 0 Then SKW_LnHead = bad: Exit Function
    If where = "here" Then
        Set p = mDoc.ActiveWindow.Selection.Range.Paragraphs(1)
        SKW_LnHead = "Will start the list again at " & p.Range.ListFormat.ListString & " " & SKW_Excerpt(p.Range.Text, 60)
    Else
        SKW_LnHead = "Will start " & c.Count & IIf(c.Count = 1, " list", " lists") & " again, one after each heading of level " & where & " whose first list runs on from before."
    End If
End Function

Public Function SKW_LnCan(ByVal where As String) As Boolean
    Dim bad As String, heads As Long
    If StillOpen() Then SKW_LnCan = Targets(where, bad, heads).Count > 0
End Function

Public Function SKW_LnRestart(ByVal where As String) As String
    Dim c As Collection, bad As String, heads As Long, v As Variant, p As Object, r As Object, lf As Object, n As Long, left1 As Object, i As Long, a As Variant
    Dim track As Boolean, missed As Long, first As Long
    If Not StillOpen() Then SKW_LnRestart = "The document this window was opened for is closed. Close this window and open it again.": Exit Function
    Set c = Targets(where, bad, heads)
    If Len(bad) > 0 Then SKW_LnRestart = bad: Exit Function
    bad = SKW_Begin("Restart List Numbering", True)
    If Len(bad) > 0 Then SKW_LnRestart = bad: Exit Function
    track = mDoc.TrackRevisions
    SKW_UndoMark mDoc
    On Error GoTo Fail
    mDoc.TrackRevisions = False
    ' ---- Word can set a list's indents back when it starts again: the ones there now are kept
    Set left1 = CreateObject("Scripting.Dictionary")
    first = c(1)
    For Each p In mDoc.Paragraphs
        i = i + 1
        If p.Range.Start >= first Then
            If Numbered(p) Then left1(i) = Array(p.LeftIndent, p.FirstLineIndent)
        End If
    Next
    ' ---- from the top: starting one again changes the numbers after it, so each is looked at when its turn comes
    For Each v In c
        SKW_Pulse
        Set r = mDoc.Content.Duplicate
        r.SetRange v, v
        Set p = r.Paragraphs(1)
        Set lf = r.ListFormat                     ' the point where the paragraph starts: given the whole paragraph, Word starts again one paragraph late
        If lf.ListValue <> StartOf(p) Then
            lf.ApplyListTemplate ListTemplate:=lf.ListTemplate, ContinuePreviousList:=False, ApplyTo:=wdListApplyToThisPointForward, DefaultListBehavior:=wdWord10ListBehavior
            Set p = r.Paragraphs(1)
            If p.Range.ListFormat.ListValue = StartOf(p) Then n = n + 1 Else missed = missed + 1
        Else
            n = n + 1
        End If
    Next
    i = 0
    For Each p In mDoc.Paragraphs
        i = i + 1
        If left1.Exists(i) Then
            a = left1(i)
            If Abs(p.LeftIndent - a(0)) > 0.05 Then p.LeftIndent = a(0)
            If Abs(p.FirstLineIndent - a(1)) > 0.05 Then p.FirstLineIndent = a(1)
        End If
    Next
    mDoc.TrackRevisions = track
    SKW_Finish
    SKW_LnRestart = n & IIf(n = 1, " list starts", " lists start") & " again. One Ctrl+Z puts it back." & IIf(missed > 0, " Word kept the number at " & missed & " more: look at " & IIf(missed = 1, "it.", "them."), "")
    Exit Function
Fail:
    bad = Err.Description
    Resume PutBack
PutBack:
    On Error Resume Next
    mDoc.TrackRevisions = track
    SKW_Finish
    SKW_PutBack mDoc
    SKW_LnRestart = "Word stopped (" & bad & "), so everything was put back."
End Function

' A number inside a line that counts by itself. look: 1 to 9, as SKW_LnLooks lists them. again: starts at the first one.
Public Function SKW_LnLooks() As String
    SKW_LnLooks = "(1), (2), (3)=4|(a), (b), (c)=5|(i), (ii), (iii)=6|1), 2), 3)=1|a), b), c)=2|i), ii), iii)=3|1., 2., 3.=7|a., b., c.=8|i., ii., iii.=9"
End Function

Public Function SKW_LnInsert(ByVal look As Long, ByVal again As Boolean) As String
    Dim r As Object, f As Object, bad As String
    If Not StillOpen() Then SKW_LnInsert = "The document this window was opened for is closed. Close this window and open it again.": Exit Function
    Set r = mDoc.ActiveWindow.Selection.Range
    bad = SKW_Begin("Insert a list number", True)
    If Len(bad) > 0 Then SKW_LnInsert = bad: Exit Function
    SKW_UndoMark mDoc
    On Error GoTo Fail
    r.Collapse wdCollapseStart
    Set f = mDoc.Fields.Add(r, wdFieldEmpty, "LISTNUM NumberDefault \l " & look & IIf(again, " \s 1", ""), False)
    SKW_Finish
    SKW_LnInsert = "Put in at the cursor. It counts on from the one before it. One Ctrl+Z takes it out."
    Exit Function
Fail:
    SKW_LnInsert = "Word could not put it in here (" & Err.Description & ")."
    SKW_Finish
End Function

' Starts a numbered list again at the paragraph the cursor is in, or the first numbered list after every heading of a level, and says how many before it does. It can also put a number that counts by itself inside a line of text, such as (a). One Ctrl+Z puts it back.
Public Sub RestartListNumbering()
    Dim msg As String
    If Documents.Count = 0 Then SKW_Say "Open a document first.": Exit Sub
    If SKW_IsQuiet() Then Exit Sub
    msg = SKW_LnOpen()
    If Len(msg) > 0 Then SKW_Say msg: Exit Sub
    frmSKWListNum.Show vbModeless
End Sub

' ---------------------------------------------------------------------
' Cross-reference: Number Only
' ---------------------------------------------------------------------

' "Figure 3-2" -> how many letters stand before the number (7); 0 when it is not a label and a number.
Public Function SKW_NoLabel(ByVal t As String) As Long
    Dim m As Object
    For Each m In SKW_TeRx("^([A-Za-z][A-Za-z.]*[ " & ChrW(160) & "]+)((?:[A-Z]|\d+|[IVX]+)(?:[.\-" & ChrW(8209) & ChrW(8211) & "][A-Za-z0-9]+)*)$").Execute(t)
        SKW_NoLabel = Len(m.SubMatches(0))
    Next
End Function

' where: "selection" or "all". doIt False: only counts (SKW_Fixable). Returns what to tell.
Public Function SKW_NumberOnly(ByVal where As String, ByVal doIt As Boolean) As String
    Dim d As Object, stories As Collection, st As Object, f As Object, bm As String, code As String, t As String, k As Long, r As Object, nm As String, was As Boolean
    Dim n As Long, bad As String, track As Boolean, fields As New Collection, wasSaved As Boolean, x As Variant, kept As Long, src As Object, rest As String
    SKW_Fixable = 0
    If Documents.Count = 0 Then SKW_NumberOnly = "Open a document first.": Exit Function
    Set d = ActiveDocument
    wasSaved = d.Saved
    bad = SKW_Begin("Cross-reference: Number Only", doIt)
    If Len(bad) > 0 Then SKW_NumberOnly = bad: Exit Function
    track = d.TrackRevisions
    was = d.Bookmarks.ShowHidden
    If doIt Then SKW_UndoMark d
    On Error GoTo Fail
    d.Bookmarks.ShowHidden = True
    If where = "selection" Then
        Set stories = New Collection
        stories.Add d.ActiveWindow.Selection.Range
    Else
        Set stories = SKW_Stories(d)
    End If
    For Each st In stories
        For Each f In st.Fields
            If f.Type = wdFieldRef Then
                bm = SKW_FieldBookmark(f)
                If Len(bm) > 0 Then
                    If d.Bookmarks.Exists(bm) And SKW_NoLabel(f.Result.Text) > 0 Then
                        If SKW_NoLabel(d.Bookmarks(bm).Range.Text) > 0 And d.Bookmarks(bm).Range.Fields.Count > 0 Then fields.Add f
                    End If
                End If
            End If
        Next
    Next
    If doIt Then d.TrackRevisions = False
    If doIt Then
        For Each x In fields
            Set f = x
            bm = SKW_FieldBookmark(f)
            Set src = d.Bookmarks(bm).Range
            t = src.Text
            k = SKW_NoLabel(t)
            rest = Mid$(t, k + 1)
            nm = Left$(bm, 39) & "n"
            If Not d.Bookmarks.Exists(nm) Then
                Set r = src.Duplicate
                r.SetRange src.Start + k, src.End
                If r.Text = rest Then d.Bookmarks.Add nm, r
            End If
            If d.Bookmarks.Exists(nm) Then
                code = f.Code.Text
                f.Code.Text = Replace(code, bm, nm, 1, 1, vbTextCompare)
                f.Update
                If f.Result.Text = rest Then
                    n = n + 1
                Else
                    f.Code.Text = code
                    f.Update
                    kept = kept + 1
                End If
            Else
                kept = kept + 1
            End If
        Next
    End If
    d.Bookmarks.ShowHidden = was
    If doIt Then d.TrackRevisions = track
    If Not doIt And wasSaved And Not d.Saved Then d.Saved = True
    SKW_Finish
    If doIt Then
        SKW_NumberOnly = n & IIf(n = 1, " cross-reference shows", " cross-references show") & " the number only. They still follow their captions. One Ctrl+Z puts it back." & _
            IIf(kept > 0, vbCr & kept & " could not be changed and stay as they were.", "")
    Else
        SKW_Fixable = fields.Count
        SKW_NumberOnly = IIf(fields.Count = 0, "No cross-reference " & IIf(where = "selection", "in the selection", "in this document") & " shows a label and a number, such as Figure 3.", _
            fields.Count & IIf(fields.Count = 1, " cross-reference", " cross-references") & IIf(where = "selection", " in the selection", " in this document") & " would show the number only, such as 3 in place of Figure 3.")
    End If
    Exit Function
Fail:
    bad = Err.Description
    Resume PutBack
PutBack:
    On Error Resume Next
    d.Bookmarks.ShowHidden = was
    If doIt Then d.TrackRevisions = track
    SKW_Finish
    If doIt Then SKW_PutBack d
    SKW_NumberOnly = "Word stopped (" & bad & ")" & IIf(doIt, ", so everything was put back.", ".")
End Function

' Takes the word Figure or Table off cross-references to captions, so Figure 3 reads 3 (for "Figures 3 and 4"). They stay cross-references and follow the caption. Works on the selected text, or the whole document when nothing is selected, and asks with the count first. One Ctrl+Z puts it back.
Public Sub CrossReferenceNumberOnly()
    Dim where As String, s As String, r As Object
    If Documents.Count = 0 Then SKW_Say "Open a document first.": Exit Sub
    If SKW_IsQuiet() Then Exit Sub
    where = "all"
    Set r = Selection.Range
    If r.End > r.Start Then where = "selection"
    s = SKW_NumberOnly(where, False)
    If SKW_Fixable = 0 Then SKW_Say s: Exit Sub
    If MsgBox(s & vbCr & vbCr & "Change " & IIf(SKW_Fixable = 1, "it", "them") & " now?", vbYesNo + vbQuestion, SKW_APP) = vbYes Then SKW_Show SKW_NumberOnly(where, True)
End Sub
