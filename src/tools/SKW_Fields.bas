Attribute VB_Name = "SKW_Fields"
' =====================================================================
' Stationkeeper Tools: fields and cross-references.
'   SafeUpdateAllFields      Update Field Codes (SKW_Numbers) under its older name, for shortcuts already set; not in the menu since
'                            1.67.0 (his card 2026-12-24, "Yes, one update button"; SKW_Setup.SKW_RetiredTools)
'   FindBrokenReferences     report: references, links and included files that are broken
'   FieldCodeReport          report: every field with its code and result
'   StyleCrossReferences     gives every cross-reference the team's character style, and makes it hold
'   ApplyCrossReferenceFixes 1.48.0: the cross-reference fixes accepted in the app's Copy Review, applied (tracked)
' Each macro calls a SKW_ function that does the work and returns a summary.
' =====================================================================
Option Explicit

' The older name of Update Field Codes, kept so shortcuts and buttons already set still work.
Public Sub SafeUpdateAllFields()
    SKW_NumbersShown
End Sub

' Lists cross-references to bookmarks that are gone, fields that show "Error!", links to places that do not exist and included files that are missing. Changes nothing.
Public Sub FindBrokenReferences()
    SKW_Show SKW_FindBrokenReferences()
End Sub

' Lists every field in the document with its type, code, result and page, so you can see what is automatic and what is typed. Changes nothing.
Public Sub FieldCodeReport()
    SKW_Show SKW_FieldCodeReport()
End Sub

' ---------------------------------------------------------------------
Private Function IsOutsideFile(ByVal t As Long) As Boolean
    IsOutsideFile = (t = wdFieldLink Or t = wdFieldIncludeText Or t = wdFieldIncludePicture Or t = wdFieldInclude)
End Function

' Updates every field, then the tables of contents and figures; fields that reach outside the document are kept as they are.
' Returns why it stopped, or "". The caller starts the Undo step and pauses track changes. bad (1.66.0): gets a row for each
' field that shows an error. reasons (1.67.0): a lost bookmark's name -> why it was left, said in place of Word's own words.
Public Function SKW_RefreshFields(ByVal d As Object, ByRef nFields As Long, ByRef nParts As Long, ByRef nKept As Long, ByRef nErr As Long, _
                                  Optional ByVal bad As Collection, Optional ByVal reasons As Object) As String
    Dim why As String, m As Object, story As Object, f As Object, locked As New Collection, i As Long, toc As Object, tof As Object
    On Error GoTo Fail
    ' 1. Lock the fields that would reach outside the document.
    For Each story In SKW_Stories(d)
        SKW_Steps story.Fields.Count, "Field"
        For Each f In story.Fields
            SKW_Step
            If IsOutsideFile(f.Type) And Not f.Locked Then
                f.Locked = True
                locked.Add f
            End If
        Next
    Next
    nKept = locked.Count
    ' 2. Update each part, then the tables of contents and figures (they need the page numbers).
    For Each story In SKW_Stories(d)
        If story.Fields.Count > 0 Then
            nParts = nParts + 1
            nFields = nFields + story.Fields.Count
            SKW_Status "Updating fields: " & SKW_StoryName(story.StoryType) & "..."
            story.Fields.Update
        End If
    Next
    For Each toc In d.TablesOfContents
        toc.Update
    Next
    For Each tof In d.TablesOfFigures
        tof.Update
    Next
    ' 3. Unlock what this tool locked.
    For i = 1 To locked.Count
        locked(i).Locked = False
    Next
    For Each story In SKW_Stories(d)
        SKW_Steps story.Fields.Count, "Field"
        For Each f In story.Fields
            SKW_Step
            If InStr(1, f.Result.Text, "Error!", vbTextCompare) > 0 Then
                nErr = nErr + 1
                If Not bad Is Nothing Then
                    why = SKW_Excerpt(f.Result.Text, 80)
                    If Not reasons Is Nothing Then
                        For Each m In SKW_TeRx("_Ref\w+", True).Execute(f.Code.Text)
                            If reasons.Exists(m.Value) Then why = reasons(m.Value)
                        Next
                    End If
                    bad.Add SKW_Row(FieldKind(f.Type), SKW_Page(f.Result), SKW_Excerpt(f.Result.Paragraphs(1).Range.Text, 80), why)
                End If
            End If
        Next
    Next
    Exit Function
Fail:
    SKW_RefreshFields = Err.Description
    If Len(SKW_RefreshFields) = 0 Then SKW_RefreshFields = "Word gave no reason"
    On Error Resume Next
    For i = 1 To locked.Count
        locked(i).Locked = False
    Next
End Function

Private Function FieldKind(ByVal t As Long) As String
    Select Case t
        Case wdFieldRef, wdFieldPageRef, wdFieldNoteRef: FieldKind = "Cross-reference"
        Case wdFieldStyleRef: FieldKind = "Heading number"
        Case Else: FieldKind = "Field"
    End Select
End Function

' The file a LINK, INCLUDETEXT or INCLUDEPICTURE field points to.
Private Function FieldFile(ByVal code As String) As String
    Dim a As Long, b As Long
    a = InStr(code, """")
    If a > 0 Then
        b = InStr(a + 1, code, """")
        If b > a Then FieldFile = Mid$(code, a + 1, b - a - 1)
    Else
        Dim p As Variant: p = Split(Trim$(code), " ")
        If UBound(p) >= 1 Then FieldFile = p(1)
    End If
    FieldFile = Replace(FieldFile, "\\", "\")
End Function

Private Function FileThere(ByVal p As String) As String
    ' "yes", "no", or "not checked" for web addresses.
    If LCase$(Left$(p, 4)) = "http" Then FileThere = "not checked": Exit Function
    On Error Resume Next
    If Len(Dir$(p)) > 0 Then FileThere = "yes" Else FileThere = "no"
    If Err.Number <> 0 Then FileThere = "no"
End Function

' What is wrong with a cross-reference field, or "": its bookmark is gone, or it shows an error. d's hidden bookmarks have to be shown.
Private Function RefTrouble(ByVal d As Object, ByVal f As Object, ByVal res As String) As String
    Dim bm As String
    bm = SKW_FieldBookmark(f)
    If Len(bm) > 0 And Not d.Bookmarks.Exists(bm) Then
        RefTrouble = "Points to bookmark " & bm & ", which is not in the document"
    ElseIf InStr(1, res, "Error!", vbTextCompare) > 0 Then
        RefTrouble = "Shows an error"
    End If
End Function

' The broken cross-references of a document, as report rows (1.74.0, D71): for Pre-Delivery Leftovers and Metadata Clean Copy. A document can
' still show a broken one's old words; a copy, or the next update, shows "Error! Reference source not found."
Public Function SKW_BrokenRefRows(ByVal d As Object) As Collection
    Dim c As New Collection, story As Object, f As Object, was As Boolean, res As String, why As String
    was = d.Bookmarks.ShowHidden
    d.Bookmarks.ShowHidden = True
    For Each story In SKW_Stories(d)
        For Each f In story.Fields
            Select Case f.Type
                Case wdFieldRef, wdFieldPageRef, wdFieldNoteRef
                    res = ""
                    On Error Resume Next
                    res = f.Result.Text
                    On Error GoTo 0
                    why = RefTrouble(d, f, res)
                    If Len(why) > 0 Then c.Add SKW_Row("Broken cross-reference", why, SKW_StoryName(story.StoryType), SKW_Page(f.Result), res)
            End Select
        Next
    Next
    d.Bookmarks.ShowHidden = was
    Set SKW_BrokenRefRows = c
End Function

Public Function SKW_FindBrokenReferences() As String
    Dim d As Object, msg As String, story As Object, f As Object, rows As New Collection, bm As String
    Dim h As Object, code As String, p As String, st As String, showHidden As Boolean, nRef As Long, res As String
    Set SKW_LastReport = Nothing
    msg = SKW_Begin("Find broken references", False)
    If Len(msg) > 0 Then SKW_FindBrokenReferences = msg: Exit Function
    Set d = ActiveDocument
    showHidden = d.Bookmarks.ShowHidden
    d.Bookmarks.ShowHidden = True
    For Each story In SKW_Stories(d)
        st = SKW_StoryName(story.StoryType)
        SKW_Steps story.Fields.Count, "Field"
        For Each f In story.Fields
            SKW_Step
            code = Trim$(f.Code.Text)
            res = ""
            On Error Resume Next
            res = f.Result.Text
            On Error GoTo 0
            Select Case f.Type
                Case wdFieldRef, wdFieldPageRef, wdFieldNoteRef
                    nRef = nRef + 1
                    bm = RefTrouble(d, f, res)
                    If Len(bm) > 0 Then rows.Add SKW_Row("Cross-reference", bm, st, SKW_Page(f.Result), IIf(bm = "Shows an error", res, code))
                Case wdFieldLink, wdFieldIncludeText, wdFieldIncludePicture, wdFieldInclude
                    p = FieldFile(Mid$(code, InStr(code & " ", " ") + 1))
                    If FileThere(p) = "no" Then
                        rows.Add SKW_Row("Outside file", SKW_FieldTypeName(f.Type) & " file not found: " & p, st, SKW_Page(f.Result), code)
                    ElseIf InStr(1, res, "Error!", vbTextCompare) > 0 Then
                        rows.Add SKW_Row("Outside file", "Shows an error", st, SKW_Page(f.Result), res)
                    End If
                Case Else
                    If InStr(1, res, "Error!", vbTextCompare) > 0 Then
                        rows.Add SKW_Row("Field error", SKW_FieldTypeName(f.Type) & " field shows an error", st, SKW_Page(f.Result), code & "  =>  " & res)
                    End If
            End Select
        Next
        SKW_Steps story.Hyperlinks.Count, "Link"
        For Each h In story.Hyperlinks
            SKW_Step
            On Error Resume Next
            bm = ""
            bm = h.SubAddress
            p = ""
            p = h.Address
            On Error GoTo 0
            If Len(p) = 0 And Len(bm) > 0 Then
                If Not d.Bookmarks.Exists(bm) Then
                    rows.Add SKW_Row("Link", "Links to bookmark " & bm & ", which is not in the document", st, SKW_Page(h.Range), h.Range.Text)
                End If
            End If
        Next
    Next
    d.Bookmarks.ShowHidden = showHidden
    SKW_Finish
    SKW_Report "Find Broken References", _
        "Checked " & nRef & " cross-reference(s), every field result, internal links and included files. " & _
        "Field results are as last updated; run Update Field Codes first for an up-to-date check. Changes nothing.", _
        Array("Rule", "Finding", "Where", "Page", "Text"), rows
    SKW_FindBrokenReferences = rows.Count & " broken reference(s) found."
End Function

' The page a field starts on, asked just in front of it with a range made from story, the text the field is in. A range made
' from the field's own code has Word show field codes in every new document from then on, in later sessions too (1.67.0).
Private Function FieldPage(ByVal story As Object, ByVal f As Object) As String
    Dim r As Object, at As Long
    at = f.Code.Start - 1
    Set r = story.Duplicate
    r.SetRange at, at
    FieldPage = SKW_Page(r)
End Function

Public Function SKW_FieldCodeReport() As String
    Dim d As Object, msg As String, story As Object, f As Object, rows As New Collection, counts As Object
    Dim nm As String, k As Variant, intro As String, res As String, total As Long
    Set SKW_LastReport = Nothing
    msg = SKW_Begin("Field code report", False)
    If Len(msg) > 0 Then SKW_FieldCodeReport = msg: Exit Function
    Set d = ActiveDocument
    Set counts = CreateObject("Scripting.Dictionary")
    For Each story In SKW_Stories(d)
        SKW_Steps story.Fields.Count, "Field"
        For Each f In story.Fields
            SKW_Step
            total = total + 1
            nm = SKW_FieldTypeName(f.Type)
            counts(nm) = counts(nm) + 1
            If rows.Count < 3000 Then
                res = ""
                On Error Resume Next
                res = f.Result.Text
                On Error GoTo 0
                rows.Add SKW_Row(nm, Trim$(f.Code.Text), res, SKW_StoryName(story.StoryType), FieldPage(story, f), IIf(f.Locked, "Locked", ""))
            End If
        Next
    Next
    SKW_Finish
    For Each k In counts.Keys
        intro = intro & k & " " & counts(k) & ", "
    Next
    If Len(intro) > 0 Then intro = "By type: " & Left$(intro, Len(intro) - 2) & "." Else intro = "The document has no fields."
    If total > rows.Count Then intro = intro & " The table shows the first " & rows.Count & " of " & total & "."
    SKW_Report "Field Code Report", intro & " Changes nothing.", Array("Type", "Code", "Result", "Where", "Page", "Locked"), rows
    SKW_FieldCodeReport = total & " field(s) listed."
End Function

' ---------------------------------------------------------------------
' Style Cross-References (1.19.0)
' ---------------------------------------------------------------------
' Word has no setting that gives cross-references a style. A cross-reference is a field (REF, PAGEREF or
' NOTEREF). This tool gives every one of them the team's character style, and sets the field so the style
' holds when fields update: the field's own switch \* CHARFORMAT makes its result take the look of the field,
' so the style is put on the whole field and \* MERGEFORMAT, which would hold the old look, is taken off.
' The style's name comes from the Global Standards: the Settings row cross_reference_style.
' Fields inside a table of contents or a table of figures are left alone.

Public Function SKW_XrefStyleName() As String
    Dim r As Object
    For Each r In SKW_WbRows("Settings")
        If r.Exists("name") Then
            If LCase$(Trim$(r("name"))) = "cross_reference_style" Then
                If r.Exists("value") Then SKW_XrefStyleName = Trim$(r("value"))
                Exit Function
            End If
        End If
    Next
End Function

Private Function XrefInToc(ByVal d As Object, ByVal f As Object, ByVal spans As Collection) As Boolean
    Dim v As Variant, p As Long
    On Error Resume Next
    If f.Code.StoryType <> wdMainTextStory Then Exit Function
    p = f.Code.Start
    For Each v In spans
        If p >= v(0) And p <= v(1) Then XrefInToc = True: Exit Function
    Next
End Function

' The cross-reference fields of a document, tables of contents and figures left out.
Private Function XrefFields(ByVal d As Object) As Collection
    Dim c As New Collection, story As Object, f As Object, spans As New Collection, t As Object
    On Error Resume Next
    For Each t In d.TablesOfContents
        spans.Add Array(t.Range.Start, t.Range.End)
    Next
    For Each t In d.TablesOfFigures
        spans.Add Array(t.Range.Start, t.Range.End)
    Next
    For Each story In SKW_Stories(d)
        If story.StoryType <> wdCommentsStory Then
            For Each f In story.Fields
                If f.Type = wdFieldRef Or f.Type = wdFieldPageRef Or f.Type = wdFieldNoteRef Then
                    If Not XrefInToc(d, f, spans) Then c.Add f
                End If
            Next
        End If
    Next
    Set XrefFields = c
End Function

Private Function XrefWhole(ByVal f As Object) As Object
    Dim r As Object
    Set r = f.Code.Duplicate
    r.SetRange f.Code.Start - 1, f.Result.End + 1
    Set XrefWhole = r
End Function

Private Function XrefStyleNow(ByVal f As Object) As String
    Dim st As Object
    On Error Resume Next
    Set st = f.Result.CharacterStyle
    If st Is Nothing Then XrefStyleNow = "(mixed)" Else XrefStyleNow = st.NameLocal
End Function

Private Function XrefHolds(ByVal f As Object) As Boolean
    XrefHolds = (InStr(1, f.Code.Text, "\* CHARFORMAT", vbTextCompare) > 0) And (InStr(1, f.Code.Text, "\* MERGEFORMAT", vbTextCompare) = 0)
End Function

Private Function XrefKind(ByVal f As Object) As String
    Select Case f.Type
        Case wdFieldPageRef: XrefKind = "Page number"
        Case wdFieldNoteRef: XrefKind = "Note number"
        Case Else: XrefKind = "Text or number"
    End Select
End Function

Public Function SKW_XrefStyleCheck(ByVal styleName As String) As String
    Dim d As Object, msg As String, rows As New Collection, f As Object, st As Object, n As Long, total As Long, cur As String, holds As Boolean
    Dim wasSaved As Boolean, pg As String, r As Object
    Set SKW_LastReport = Nothing
    SKW_Fixable = 0
    msg = SKW_Begin("Style cross-references: reading", False)
    If Len(msg) > 0 Then SKW_XrefStyleCheck = msg: Exit Function
    Set d = ActiveDocument
    wasSaved = d.Saved
    If Len(styleName) = 0 Then styleName = SKW_XrefStyleName()
    Set st = SKW_GetStyle(d, styleName)
    If Len(styleName) = 0 Or st Is Nothing Then
        SKW_Finish
        SKW_XrefStyleCheck = IIf(Len(styleName) = 0, "No cross-reference style is named. Put a row named cross_reference_style on the Global Standards' Settings sheet with the style's name as its value.", _
            "The style " & styleName & " is not in this document. Bring it in first (Import Global Styles).") & " Nothing was read."
        Exit Function
    End If
    If st.Type <> wdStyleTypeCharacter And st.Type <> 6 Then
        SKW_Finish
        SKW_XrefStyleCheck = styleName & " is a paragraph style. A cross-reference sits inside a paragraph, so it needs a character style. Nothing was read."
        Exit Function
    End If
    For Each f In XrefFields(d)
        total = total + 1
        cur = XrefStyleNow(f)
        holds = XrefHolds(f)
        If StrComp(cur, st.NameLocal, vbTextCompare) <> 0 Or Not holds Then
            n = n + 1
            If n <= 300 Then
                pg = ""
                On Error Resume Next
                Set r = f.Result
                pg = r.Information(wdActiveEndAdjustedPageNumber)
                On Error GoTo 0
                rows.Add SKW_Row(pg, XrefKind(f), Left$(Replace(f.Result.Text, vbCr, " "), 80), cur, IIf(holds, "Yes", "No"), _
                    IIf(StrComp(cur, st.NameLocal, vbTextCompare) <> 0, "Takes " & st.NameLocal, "Keeps its style") & IIf(holds, "", "; set to hold it when fields update"))
            End If
        End If
    Next
    If wasSaved And Not d.Saved Then d.Saved = True
    SKW_Finish
    SKW_Fixable = n
    msg = total & " cross-reference(s): " & n & " are not in " & st.NameLocal & ", or would lose it when fields update."
    If n > 0 Then
        SKW_Report "Style Cross-References", msg & " The fix puts " & st.NameLocal & " on each whole field and sets the field to keep it (\* CHARFORMAT in place of \* MERGEFORMAT), " & _
            "so the style stays when the document's fields update. Fields inside a table of contents or a table of figures are left alone. Changes nothing." & _
            IIf(n > 300, " The first 300 are listed.", ""), Array("Page", "Kind", "Shows", "Style now", "Holds on update", "What the fix does"), rows
    End If
    SKW_XrefStyleCheck = msg
End Function

Public Function SKW_XrefStyleApply(ByVal styleName As String) As String
    Dim d As Object, msg As String, f As Object, st As Object, n As Long, total As Long, t As String, p As Long, ed As String, fs As Collection
    Set SKW_LastReport = Nothing
    If Documents.Count = 0 Then SKW_XrefStyleApply = "Open a document first.": Exit Function
    Set d = ActiveDocument
    If Len(styleName) = 0 Then styleName = SKW_XrefStyleName()
    Set st = SKW_GetStyle(d, styleName)
    If Len(styleName) = 0 Or st Is Nothing Then SKW_XrefStyleApply = "The cross-reference style is not named or is not in this document. Nothing was changed.": Exit Function
    If st.Type <> wdStyleTypeCharacter And st.Type <> 6 Then SKW_XrefStyleApply = styleName & " is a paragraph style; a cross-reference needs a character style. Nothing was changed.": Exit Function
    msg = SKW_Begin("Style cross-references", True)
    If Len(msg) > 0 Then SKW_XrefStyleApply = msg: Exit Function
    On Error GoTo Fail
    Set fs = XrefFields(d)
    SKW_Steps fs.Count, "Cross-reference"
    For Each f In fs
        SKW_Step
        total = total + 1
        If StrComp(XrefStyleNow(f), st.NameLocal, vbTextCompare) <> 0 Or Not XrefHolds(f) Then
            If Not XrefHolds(f) Then
                t = f.Code.Text
                p = InStr(1, t, "\* MERGEFORMAT", vbTextCompare)
                Do While p > 0
                    t = Left$(t, p - 1) & Mid$(t, p + Len("\* MERGEFORMAT"))
                    p = InStr(1, t, "\* MERGEFORMAT", vbTextCompare)
                Loop
                If InStr(1, t, "\* CHARFORMAT", vbTextCompare) = 0 Then t = RTrim$(t) & " \* CHARFORMAT "
                f.Code.Text = t
            End If
            XrefWhole(f).Style = st
            n = n + 1
        End If
    Next
    SKW_Finish
    SKW_XrefStyleApply = n & " of " & total & " cross-reference(s) set to " & st.NameLocal & ", and set to keep it when fields update." & vbCr & "One Ctrl+Z undoes it."
    Exit Function
Fail:
    ed = Err.Description
    SKW_Finish
    SKW_XrefStyleApply = "Stopped: " & ed & ". Press Ctrl+Z to undo what was done."
End Function

' Gives every cross-reference in the document the Global cross-reference character style, and sets each one to keep it when fields update. The style's name comes from the Global Standards (Settings: cross_reference_style); without one you pick from the document's character styles. Reports first. Tables of contents and figures are left alone. One Ctrl+Z undoes it.
Public Sub StyleCrossReferences()
    Dim nm As String, msg As String, d As Object, st As Object, lines As String, names As New Collection, pick As String, i As Long, dpf As String
    If SKW_IsQuiet() Then Exit Sub
    If Documents.Count = 0 Then SKW_Say "Open a document first.": Exit Sub
    Set d = ActiveDocument
    nm = SKW_XrefStyleName()
    If Len(nm) = 0 Then
        ' No standard yet: pick from the character styles this document has, by number.
        dpf = d.Styles(wdStyleDefaultParagraphFont).NameLocal
        For Each st In d.Styles
            If st.Type = wdStyleTypeCharacter And st.InUse And names.Count < 40 Then
                If st.NameLocal <> dpf Then names.Add st.NameLocal: lines = lines & vbCr & names.Count & "  " & st.NameLocal
            End If
        Next
        If names.Count = 0 Then SKW_Say "This document has no character style to give its cross-references. Make or bring in the style first.": Exit Sub
        pick = InputBox("The Global Standards name no cross-reference style (Settings: cross_reference_style)." & vbCr & vbCr & _
            "Which character style do cross-references take? Type its number." & vbCr & lines, "Style Cross-References", "")
        i = Val(pick)
        If i < 1 Or i > names.Count Then Exit Sub
        nm = names(i)
    End If
    SKW_Fixable = 0
    msg = SKW_XrefStyleCheck(nm)
    If SKW_Fixable <= 0 Or SKW_LastReport Is Nothing Then SKW_Show msg: Exit Sub
    If MsgBox(msg & vbCr & vbCr & "Give the " & SKW_Fixable & " cross-reference(s) the style " & nm & " now?" & vbCr & vbCr & _
        "One Ctrl+Z undoes it. The report stays open.", vbYesNo + vbQuestion, SKW_APP) <> vbYes Then Exit Sub
    d.Activate
    SKW_Show SKW_XrefStyleApply(nm)
End Sub

' =====================================================================
' 1.48.0 (M-XR, with Stationkeeper 4.253.0 XR1 to XR3; claude/stationkeeper-cross-references-direction.md, his pick of
' 2026-12-20 "Technical Editing, a Copy Review check"): Apply Cross-reference Fixes. The app's Copy Review finds every
' cross-reference; the ones accepted there are written, when the edited copy is made, to
' <effort's folder>\Stationkeeper Data\xref_fixes.json (or a Stationkeeper Data folder beside the draft with no effort):
'   {"format": 1, "written": "...", "drafts": {"<draft file name>": {"checked": "...", "copy": "<edited copy name>",
'     "fixes": [{"key", "do": "update" | "relink" | "link" | "range", "para", "context", "shown", "old", "typed", "as",
'                "target": {"kind": "caption" | "heading", "label", "number", "text", "bookmark"}}]}}}
' update: the field to bookmark old in the paragraph that holds context is updated. relink: that field is pointed at the
' target (its bookmark when the document has it, else Word's own cross-reference to the heading or caption). link: the
' typed words in that paragraph become a cross-reference to the target. as: label_number, number, text or page. range (1.67.0,
' with Stationkeeper 4.345.0): typed, a range or list that may hold fields, becomes "parts": [{"text"} | {"text", "target"}],
' the words and each number live (SKW_RefRange).
' Runs on the draft or its edited copy, with tracked changes on; text that changed since the check is skipped and listed.
' =====================================================================

' Applies the cross-reference fixes accepted in the Stationkeeper app's Copy Review to this document (the draft or its edited copy): updates, re-points and links them, with tracked changes on, then lists each one with its page. One Ctrl+Z undoes it.
Public Sub ApplyCrossReferenceFixes()
    SKW_Show SKW_ApplyCrossReferenceFixes("")
End Sub

Public Function SKW_XrGet(ByVal o As Object, ByVal k As String) As String
    SKW_XrGet = XrGet(o, k)
End Function

' What a fix points to, in words.
Public Function SKW_XrTarget(ByVal fx As Object) As String
    Dim p As Object
    If XrGet(fx, "do") = "range" Then                  ' 1.67.0: a range or list, as it will read
        For Each p In fx("parts")
            SKW_XrTarget = SKW_XrTarget & XrGet(p, "text")
        Next
        Exit Function
    End If
    SKW_XrTarget = XrGet(XrObj(fx, "target"), "text")
    If Len(SKW_XrTarget) = 0 Then SKW_XrTarget = "updated"
End Function

Private Function XrGet(ByVal o As Object, ByVal k As String) As String
    If o Is Nothing Then Exit Function
    If TypeName(o) <> "Dictionary" Then Exit Function
    If Not o.Exists(k) Then Exit Function
    If IsObject(o(k)) Then Exit Function
    If IsNull(o(k)) Then Exit Function
    XrGet = CStr(o(k))
End Function

Private Function XrObj(ByVal o As Object, ByVal k As String) As Object
    On Error Resume Next
    If o Is Nothing Then Exit Function
    If o.Exists(k) Then
        If IsObject(o(k)) Then Set XrObj = o(k)
    End If
End Function

' Text compared loosely: one space, no case, straight dashes.
Private Function XrNorm(ByVal s As String) As String
    s = Replace(s, ChrW(8211), "-"): s = Replace(s, ChrW(8208), "-"): s = Replace(s, ChrW(8209), "-")
    s = Replace(s, vbTab, " "): s = Replace(s, Chr$(160), " "): s = Replace(s, vbCr, " "): s = Replace(s, Chr$(7), " ")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    XrNorm = LCase$(Trim$(s))
End Function

' The xref_fixes.json for this document, or "".
Public Function SKW_XrFile(ByVal d As Object) As String
    Dim dd As String
    dd = SKW_XsDataDir(d)
    If Len(dd) > 0 Then
        If Len(Dir$(dd & "\xref_fixes.json")) > 0 Then SKW_XrFile = dd & "\xref_fixes.json"
    End If
End Function

' The paragraph that holds a fix: found by its words (the sentence the app read), nearest to the app's paragraph number.
Private Function XrPara(ByVal d As Object, ByVal fx As Object) As Object
    Dim ctx As String, bits(1) As String, k As Long, hits As Collection, h As Object, best As Object, gap As Long, bestGap As Long
    Dim para As Long
    ctx = XrGet(fx, "context")
    para = Val(XrGet(fx, "para"))
    If Len(ctx) = 0 Then Exit Function
    bits(0) = Left$(ctx, 60)
    bits(1) = Right$(ctx, 60)
    bestGap = -1
    For k = 0 To 1
        Set hits = SKW_TextRanges(d.Content, SKW_FuFindText(bits(k)), False, True, False, 40)
        For Each h In hits
            gap = Abs(d.Range(0, h.Start).Paragraphs.Count - para)
            If bestGap < 0 Or gap < bestGap Then Set best = h: bestGap = gap
        Next
        If Not best Is Nothing Then Exit For
    Next
    If Not best Is Nothing Then Set XrPara = best.Paragraphs(1).Range Else Set XrPara = SKW_RgParaNear(d, bits(0), para)
End Function

' The REF, PAGEREF or NOTEREF field in r that points to bookmark old.
Private Function XrField(ByVal r As Object, ByVal old As String) As Object
    Dim f As Object, parts As Variant, i As Long
    If Len(old) = 0 Then Exit Function
    For Each f In r.Fields
        parts = Split(Trim$(f.Code.Text), " ")
        For i = 1 To UBound(parts)
            If StrComp(Replace(parts(i), """", ""), old, vbTextCompare) = 0 Then Set XrField = f: Exit Function
        Next
    Next
End Function

' Word's cross-reference to the target in place of r. Returns "" or why it could not be made.
Private Function XrInsert(ByVal d As Object, ByVal r As Object, ByVal t As Object, ByVal how As String) As String
    Dim kind As String, label As String, items As Variant, i As Long, idx As Long, want As String, it As String
    Dim refType As Variant, refKind As Long
    kind = XrGet(t, "kind")
    On Error GoTo Bad
    If kind = "heading" Then
        refType = 1                                    ' wdRefTypeHeading
        items = d.GetCrossReferenceItems(1)
        want = XrNorm(XrGet(t, "text"))
        For i = LBound(items) To UBound(items)
            it = XrNorm(CStr(items(i)))
            If Len(want) > 0 And Right$(it, Len(want)) = want Then idx = i - LBound(items) + 1: Exit For
        Next
        Select Case how
            Case "number": refKind = -4                ' wdNumberFullContext
                If idx > 0 Then
                    it = Trim$(CStr(items(LBound(items) + idx - 1)))
                    If Not (it Like "[0-9]*" Or it Like "[A-Z][.)-]*" Or it Like "[A-Z][0-9]*") Then
                        it = XrNorm(it)                ' 1.67.0: "Appendix A" counted by Word, or typed in the heading
                        If Not SKW_RgCounted(Left$(it, Len(it) - Len(want))) Then XrInsert = SKW_RgLinkTyped(d, r, t): Exit Function
                    End If
                End If
            Case "page": refKind = 7                   ' wdPageNumber
            Case Else: refKind = -1                    ' wdContentText
        End Select
    Else
        label = XrGet(t, "label")
        refType = label
        items = d.GetCrossReferenceItems(label)
        want = XrNorm(label & " " & XrGet(t, "number"))
        For i = LBound(items) To UBound(items)
            it = XrNorm(CStr(items(i)))
            If Left$(it, Len(want)) = want And Not (Mid$(it, Len(want) + 1, 1) Like "[0-9]") Then idx = i - LBound(items) + 1: Exit For
        Next
        Select Case how
            Case "page": refKind = 7
            Case "text": refKind = 4                   ' wdOnlyCaptionText
            Case Else: refKind = 3                     ' wdOnlyLabelAndNumber
        End Select
    End If
    If idx = 0 Then XrInsert = "the target is not in this document (" & XrGet(t, "text") & ")": Exit Function
    r.InsertCrossReference ReferenceType:=refType, ReferenceKind:=refKind, ReferenceItem:=idx, InsertAsHyperlink:=True
    Exit Function
Bad:
    XrInsert = "Word could not make the cross-reference (" & Err.Description & ")"
End Function

' The draft's entry in the file: by this document's name, as the draft or its edited copy; the one entry when only one.
Private Function XrDraft(ByVal drafts As Object, ByVal nm As String, ByRef which As String) As Object
    Dim k As Variant
    For Each k In drafts.Keys
        If StrComp(CStr(k), nm, vbTextCompare) = 0 Or StrComp(XrGet(drafts(k), "copy"), nm, vbTextCompare) = 0 Then
            Set XrDraft = drafts(k): which = CStr(k): Exit Function
        End If
    Next
    If drafts.Count = 1 Then which = CStr(drafts.Keys()(0)): Set XrDraft = drafts(which)
End Function

' One accepted fix made in the document (tracked changes and hidden bookmarks are on). Returns "" or why it was skipped; pg: its page.
' known: the place, when SKW_XrWaits found it before other changes to its sentence.
Public Function SKW_XrOne(ByVal d As Object, ByVal fx As Object, ByRef pg As String, Optional ByVal known As Object = Nothing) As String
    Dim pr As Object, f As Object, r As Object, t As Object, dowhat As String, old As String, bm As String, code As String, why As String
    dowhat = XrGet(fx, "do"): old = XrGet(fx, "old")
    Set t = XrObj(fx, "target")
    If known Is Nothing Then Set pr = XrPara(d, fx) Else Set pr = known.Paragraphs(1).Range
    If pr Is Nothing Then
        why = "its sentence is not in this document any more"
    ElseIf dowhat = "update" Or dowhat = "relink" Then
        Set f = XrField(pr, old)
        If f Is Nothing Then
            why = "the cross-reference is not in its sentence any more"
        ElseIf dowhat = "update" Then
            f.Update
            If InStr(1, f.Result.Text, "Error!", vbTextCompare) > 0 Then why = "Word still shows an error after the update"
        Else
            bm = XrGet(t, "bookmark")
            If Len(bm) > 0 And d.Bookmarks.Exists(bm) Then
                code = f.Code.Text
                f.Code.Text = Replace(code, old, bm, 1, 1, vbTextCompare)
                f.Update
            Else
                Set r = d.Range(f.Code.Start - 1, f.Result.End + 1)
                why = XrInsert(d, r, t, XrGet(fx, "as"))
            End If
        End If
        If Len(why) = 0 Then pg = CStr(pr.Information(wdActiveEndPageNumber))
    ElseIf dowhat = "link" Then
        If known Is Nothing Then Set r = XrTyped(pr, fx) Else Set r = known.Duplicate
        If r Is Nothing Then
            why = "the typed words are not in its sentence any more"
        Else
            pg = CStr(r.Information(wdActiveEndPageNumber))
            why = XrInsert(d, r, t, XrGet(fx, "as"))
        End If
    ElseIf dowhat = "range" Then                       ' 1.67.0 (RF-2)
        If known Is Nothing Then Set r = SKW_RgFind(pr, XrGet(fx, "typed")) Else Set r = known.Duplicate
        If r Is Nothing Then
            why = "the range is not in its sentence any more"
        Else
            pg = CStr(r.Information(wdActiveEndPageNumber))
            why = SKW_RgOne(d, r, fx)
        End If
    Else
        why = "the app asked for something this version does not know (" & dowhat & ")"
    End If
    SKW_XrOne = why
End Function

' The typed reference a fix links, not yet a cross-reference, in pr.
Private Function XrTyped(ByVal pr As Object, ByVal fx As Object) As Object
    Dim h As Object
    For Each h In SKW_TextRanges(pr, SKW_FuFindText(XrGet(fx, "typed")), False, True, False, 20)
        If h.Fields.Count = 0 And Not XrDeleted(h) Then Set XrTyped = h: Exit Function
    Next
End Function

' True when a tracked deletion holds all of r: the change was made, and waits to be accepted.
Private Function XrDeleted(ByVal r As Object) As Boolean
    Dim x As Object
    On Error Resume Next
    For Each x In r.Revisions
        If x.Type = wdRevisionDelete Then
            If x.Range.Start <= r.Start And x.Range.End >= r.End Then XrDeleted = True: Exit Function
        End If
    Next
End Function

Public Function SKW_XrDeleted(ByVal r As Object) As Boolean   ' 1.68.0, for SKW_RefList
    SKW_XrDeleted = XrDeleted(r)
End Function

' Where a fix still waits to be made (1.59.0, the Technical Edit window), or Nothing: made already, or its words are gone.
' failed: Word stopped while looking, so whether it waits is not known (1.74.0).
Public Function SKW_XrWaits(ByVal d As Object, ByVal fx As Object, Optional ByRef failed As Boolean) As Object
    Dim pr As Object, f As Object, dowhat As String, now1 As String
    failed = False
    On Error GoTo Bad
    Set pr = XrPara(d, fx)
    If pr Is Nothing Then Exit Function
    dowhat = XrGet(fx, "do")
    If dowhat = "link" Then
        Set SKW_XrWaits = XrTyped(pr, fx)
        Exit Function
    End If
    If dowhat = "range" Then
        Set SKW_XrWaits = SKW_RgFind(pr, XrGet(fx, "typed"))
        Exit Function
    End If
    Set f = XrField(pr, XrGet(fx, "old"))
    If f Is Nothing Then Exit Function
    If XrDeleted(f.Result) Then Exit Function
    If dowhat = "update" Then
        now1 = XrNorm(f.Result.Text)
        If now1 <> XrNorm(XrGet(fx, "shown")) And InStr(1, now1, "error!", vbTextCompare) = 0 Then Exit Function
    End If
    Set SKW_XrWaits = f.Result.Duplicate
    Exit Function
Bad:
    failed = True
    Set SKW_XrWaits = Nothing
End Function

' The fixes the app's Copy Review accepted for this document (1.59.0), an empty list when there are none to read.
Public Function SKW_XrFixes(ByVal d As Object) As Collection
    Dim p As String, data As Object, drafts As Object, entry As Object, which As String, c As Collection
    Set c = New Collection
    Set SKW_XrFixes = c
    p = SKW_XrFile(d)
    If Len(p) = 0 Then Exit Function
    On Error GoTo Done
    Set data = SKW_Json(SKW_ReadUtf8(p))
    If XrGet(data, "format") <> "1" Then Exit Function
    Set drafts = XrObj(data, "drafts")
    If drafts Is Nothing Then Exit Function
    Set entry = XrDraft(drafts, d.Name, which)
    If entry Is Nothing Then Exit Function
    If TypeName(entry("fixes")) = "Collection" Then Set SKW_XrFixes = entry("fixes")
Done:
End Function

' mode: "" asks first; "all" applies with no question (tests). Returns the summary, or "NO|why" with nothing to apply.
Public Function SKW_ApplyCrossReferenceFixes(ByVal mode As String) As String
    Dim d As Object, p As String, data As Object, drafts As Object, entry As Object, which As String, fixes As Collection
    Dim fx As Object, t As Object, rows As New Collection, why As String, msg As String
    Dim nDone As Long, nSkip As Long, track As Boolean, showHidden As Boolean, dowhat As String, pg As String
    Set SKW_LastReport = Nothing
    If Documents.Count = 0 Then SKW_ApplyCrossReferenceFixes = "Open a document first.": Exit Function
    Set d = ActiveDocument
    p = SKW_XrFile(d)
    If Len(p) = 0 Then
        SKW_ApplyCrossReferenceFixes = "NO|No cross-reference fixes from the Stationkeeper app for this document. In the app, Technical Editing > " & _
            "Copy Review: review the draft, accept cross-references, then Make the edited copy. (Looked in the Stationkeeper Data " & _
            "folder of the effort's folder this document is in, and of the linked effort.)"
        Exit Function
    End If
    On Error GoTo Unreadable
    Set data = SKW_Json(SKW_ReadUtf8(p))
    If data Is Nothing Then GoTo Unreadable
    If XrGet(data, "format") <> "1" Then GoTo Unreadable
    Set drafts = XrObj(data, "drafts")
    If drafts Is Nothing Then GoTo Unreadable
    On Error GoTo 0
    Set entry = XrDraft(drafts, d.Name, which)
    If entry Is Nothing Then
        SKW_ApplyCrossReferenceFixes = "NO|The Stationkeeper app's cross-reference fixes name other drafts, not " & d.Name & ". Open the draft (or its edited copy) they were made for."
        Exit Function
    End If
    Set fixes = Nothing
    On Error Resume Next
    Set fixes = entry("fixes")
    On Error GoTo 0
    If fixes Is Nothing Then Set fixes = New Collection
    If fixes.Count = 0 Then
        SKW_ApplyCrossReferenceFixes = "NO|No cross-reference of " & which & " was accepted in the Stationkeeper app's Copy Review (checked " & XrGet(entry, "checked") & ")."
        Exit Function
    End If
    If mode = "" And Not SKW_IsQuiet() Then
        If MsgBox(fixes.Count & " cross-reference fix(es) from the Stationkeeper app's Copy Review for " & which & " (checked " & _
            XrGet(entry, "checked") & ")." & vbCr & vbCr & "Apply them to " & d.Name & " now, with tracked changes on? One Ctrl+Z undoes it.", _
            vbYesNo + vbQuestion, SKW_APP) <> vbYes Then
            SKW_ApplyCrossReferenceFixes = "Nothing was changed."
            Exit Function
        End If
    End If
    msg = SKW_Begin("Apply cross-reference fixes", True)
    If Len(msg) > 0 Then SKW_ApplyCrossReferenceFixes = msg: Exit Function
    track = d.TrackRevisions
    showHidden = d.Bookmarks.ShowHidden
    d.Bookmarks.ShowHidden = True
    d.TrackRevisions = True
    On Error GoTo Fail
    SKW_Steps fixes.Count, "Cross-reference"
    For Each fx In fixes
        SKW_Step
        pg = ""
        dowhat = XrGet(fx, "do")
        Set t = XrObj(fx, "target")
        why = SKW_XrOne(d, fx, pg)
        If Len(why) = 0 Then nDone = nDone + 1 Else nSkip = nSkip + 1: pg = ""
        rows.Add Array(IIf(dowhat = "update", "Update", IIf(dowhat = "relink", "Point to", IIf(dowhat = "range", "Range", "Link"))), XrGet(fx, "shown"), _
            IIf(dowhat = "range", SKW_XrTarget(fx), XrGet(t, "text")), IIf(Len(why) = 0, "Done", "Skipped: " & why), pg, Left$(XrGet(fx, "context"), 120))
    Next
    d.TrackRevisions = track
    d.Bookmarks.ShowHidden = showHidden
    SKW_Finish
    Set SKW_LastReport = SKW_Report("Cross-reference fixes", nDone & " of " & fixes.Count & " cross-reference fix(es) from the Stationkeeper app's Copy Review applied to " & _
        d.Name & ", with tracked changes on. " & IIf(nSkip > 0, nSkip & " skipped (listed with why). ", "") & "The page says where each one is.", _
        Array("Fix", "Shows", "Points to", "Result", "Page", "Sentence"), rows)
    SKW_ApplyCrossReferenceFixes = "Applied " & nDone & " cross-reference fix(es) from the Stationkeeper app's Copy Review" & _
        IIf(nSkip > 0, "; " & nSkip & " skipped (the report says why)", "") & ". One Ctrl+Z undoes it."
    Exit Function
Unreadable:
    SKW_ApplyCrossReferenceFixes = "NO|The cross-reference fixes file cannot be read (" & p & "). Make the edited copy again in the Stationkeeper app's Copy Review to write it."
    Exit Function
Fail:
    msg = Err.Description
    On Error Resume Next
    d.TrackRevisions = track
    d.Bookmarks.ShowHidden = showHidden
    SKW_Finish
    SKW_ApplyCrossReferenceFixes = "Stopped: " & msg & ". Press Ctrl+Z to undo what was done."
End Function
