Attribute VB_Name = "SKW_FieldNeed"
' =====================================================================
' Stationkeeper Tools: Insert a Field (1.67.0, open item 270, RF-4; claude/stationkeeper-cross-references-direction.md,
' "References that hold, ranges, and fields by what they do", point 7; his pick 2026-12-23, "Both, from one list").
'   InsertField       opens a window: pick what you need in plain words, answer one or two questions, and the field goes in at
'                     the cursor, in the text or in a header or footer.
' The list is the app's (fieldneeds.py, handed over in designs.json as "fields"), so Word and Rules, Field Recipes offer the same
' ones and write the same codes. Two rows need a place in the open document and are made here only: a range (SKW_RefRange's own
' window) and a reference with its page. Nothing here writes to the app's lists.
' Answers travel as one string, joined with tabs, in the order the row asks them.
' =====================================================================
Option Explicit

Private mDoc As Object
Private mRows As Collection
Private mCaps As Boolean             ' the captions have been read
Private mCapsBad As String

' ---------------------------------------------------------------------
' The list
' ---------------------------------------------------------------------
Public Function SKW_FnOpen() As String
    Dim r As Object
    mCaps = False: mCapsBad = ""
    Set mRows = New Collection
    SKW_FnOpen = SKW_RgDoc()
    If Len(SKW_FnOpen) > 0 Then Exit Function
    Set mDoc = ActiveDocument
    SKW_FnOpen = SKW_NoDesigns()
    If Len(SKW_FnOpen) > 0 Then Exit Function
    For Each r In SKW_DesignRows("fields")               ' a row this version can't write is left out
        If Len(SKW_XrGet(r, "text")) > 0 Or SKW_XrGet(r, "id") = "range" Or SKW_XrGet(r, "id") = "ref_page" Then mRows.Add r
    Next
    If mRows.Count = 0 Then SKW_FnOpen = "The linked effort's files come from an older Stationkeeper. Open the effort in Stationkeeper 4.347.0 or later once, then try again."
End Function

Public Function SKW_FnNames() As String
    Dim r As Object
    For Each r In mRows
        SKW_FnNames = SKW_FnNames & IIf(Len(SKW_FnNames) > 0, vbCr, "") & SKW_XrGet(r, "name")
    Next
End Function

' One of a row's own words: "id", "name", "note", "where".
Public Function SKW_FnSays(ByVal i As Long, ByVal key As String) As String
    If i >= 1 And i <= mRows.Count Then SKW_FnSays = SKW_XrGet(mRows(i), key)
End Function

Public Function SKW_FnAsks(ByVal i As Long) As Long
    If SKW_FnSays(i, "id") = "ref_page" Then SKW_FnAsks = 2 Else SKW_FnAsks = mRows(i)("asks").Count
End Function

' Question k of a row: its words, its kind, the answer to start with and the answers to pick from (one a line), joined with tabs.
Public Function SKW_FnAsk(ByVal i As Long, ByVal k As Long) As String
    Dim a As Object, o As Variant, opts As String, kinds As String
    If SKW_FnSays(i, "id") = "ref_page" Then
        ReadCaps
        If Len(mCapsBad) = 0 Then kinds = Replace(SKW_RgKinds(), "|", vbLf)
        If k = 1 Then
            SKW_FnAsk = "What do you refer to?" & vbTab & "pick" & vbTab & Split(kinds & vbLf, vbLf)(0) & vbTab & kinds
        Else
            opts = SKW_FnCaptions(Split(kinds & vbLf, vbLf)(0))
            SKW_FnAsk = "Which one?" & vbTab & "pick" & vbTab & Split(opts & vbLf, vbLf)(0) & vbTab & opts
        End If
        Exit Function
    End If
    Set a = mRows(i)("asks")(k)
    For Each o In a("options")
        If SKW_XrGet(a, "kind") <> "style" Or IsLevel(CStr(o)) Or HasStyle(CStr(o)) Then opts = opts & IIf(Len(opts) > 0, vbLf, "") & o
    Next
    SKW_FnAsk = SKW_XrGet(a, "words") & vbTab & SKW_XrGet(a, "kind") & vbTab & SKW_XrGet(a, "value") & vbTab & opts
End Function

' A kind's captions, one a line.
Public Function SKW_FnCaptions(ByVal label As String) As String
    ReadCaps
    If Len(mCapsBad) = 0 Then SKW_FnCaptions = Replace(SKW_RgChoices(label), vbCr, vbLf)
End Function

Private Sub ReadCaps()
    If mCaps Then Exit Sub
    mCapsBad = SKW_RgOpen()
    mCaps = True
End Sub

Private Function IsLevel(ByVal v As String) As Boolean
    IsLevel = v Like "Heading [1-9]"
End Function

Private Function HasStyle(ByVal nm As String) As Boolean
    HasStyle = Not (SKW_GetStyle(mDoc, nm) Is Nothing)
End Function

' ---------------------------------------------------------------------
' What it writes. The same rules as the app's fieldneeds.problem and fieldneeds.text.
' ---------------------------------------------------------------------
Private Function Answer(ByVal given As String, ByVal k As Long) As String
    Dim v As Variant
    v = Split(given, vbTab)
    If k - 1 <= UBound(v) Then Answer = Trim$(SKW_TeRx("\s+").Replace(v(k - 1), " "))
End Function

' Why these answers can't be used, or "".
Public Function SKW_FnProblem(ByVal i As Long, ByVal given As String) As String
    Dim k As Long, v As String, kind As String, id As String
    id = SKW_FnSays(i, "id")
    If id = "range" Then Exit Function
    If id = "ref_page" Then
        ReadCaps
        SKW_FnProblem = mCapsBad
        If Len(mCapsBad) = 0 And PlaceOf(given) = 0 Then SKW_FnProblem = "Pick the one to refer to."
        Exit Function
    End If
    For k = 1 To SKW_FnAsks(i)
        v = Answer(given, k)
        kind = SKW_XrGet(mRows(i)("asks")(k), "kind")
        Select Case kind
            Case "style", "property"
                If Len(v) = 0 Then
                    SKW_FnProblem = IIf(kind = "style", "Pick a style.", "Pick one, or type its name.")
                ElseIf SKW_TeRx("[""" & ChrW(8220) & ChrW(8221) & "{}\\]").Test(v) Then
                    SKW_FnProblem = "A name cannot hold quotation marks, braces or a backslash."
                End If
            Case "level"
                If Not IsLevel(v) Then SKW_FnProblem = "Pick a heading level."
            Case "label", "word"
                If Not SKW_TeRx("^[A-Za-z" & ChrW(192) & "-" & ChrW(591) & "][\w" & ChrW(192) & "-" & ChrW(591) & " \-]{0,39}$").Test(v) Then _
                    SKW_FnProblem = "Use a word that starts with a letter and holds letters, numbers, spaces or hyphens."
            Case "number"
                If Not SKW_TeRx("^\d{1,6}$").Test(v) Then SKW_FnProblem = "The first number is a whole number."
        End Select
        If Len(SKW_FnProblem) > 0 Then Exit Function
    Next
End Function

' Words, and each field in { }. "" when the answers can't be used or the row is made another way.
Public Function SKW_FnText(ByVal i As Long, ByVal given As String) As String
    Dim t As String, k As Long, v As String, key As String, kind As String
    If SKW_FnSays(i, "id") = "range" Or SKW_FnSays(i, "id") = "ref_page" Then Exit Function
    If Len(SKW_FnProblem(i, given)) > 0 Then Exit Function
    t = SKW_XrGet(mRows(i), "text")
    For k = 1 To SKW_FnAsks(i)
        If SKW_XrGet(mRows(i)("asks")(k), "key") = "start" And CLng(Val(Answer(given, k))) <> 1 And Len(SKW_XrGet(mRows(i), "text_from")) > 0 Then t = SKW_XrGet(mRows(i), "text_from")
    Next
    For k = 1 To SKW_FnAsks(i)
        v = Answer(given, k)
        key = SKW_XrGet(mRows(i)("asks")(k), "key")
        kind = SKW_XrGet(mRows(i)("asks")(k), "kind")
        t = Replace(t, "<" & key & ":id>", SKW_TeRx("[ \-]+").Replace(v, "_"))
        If kind = "number" Then t = Replace(t, "<" & key & "-1>", CStr(CLng(v) - 1))
        If kind = "style" Or kind = "level" Then v = IIf(IsLevel(v), Right$(v, 1), """" & v & """")
        t = Replace(t, "<" & key & ">", v)
    Next
    SKW_FnText = t
End Function

' What it looks like: the app's own sample, with a word, a label or a first number put in as answered.
Public Function SKW_FnExample(ByVal i As Long, ByVal given As String) As String
    Dim s As String, k As Long, v As String, was As String
    If SKW_FnSays(i, "id") = "ref_page" Then
        If Len(SKW_FnProblem(i, given)) = 0 Then SKW_FnExample = Answer(given, 1) & " " & Split(Answer(given, 2) & " ", " ")(0) & " on page 14"
        Exit Function
    End If
    s = SKW_FnSays(i, "sample")
    For k = 1 To SKW_FnAsks(i)
        v = Answer(given, k)
        was = SKW_XrGet(mRows(i)("asks")(k), "value")
        Select Case SKW_XrGet(mRows(i)("asks")(k), "kind")
            Case "label", "word": s = Replace(Replace(s, was, v), LCase$(was) & "'", LCase$(v) & "'")
            Case "number": If Right$(s, Len(was) + 1) = " " & was Then s = Left$(s, Len(s) - Len(was)) & v
        End Select
    Next
    SKW_FnExample = s
End Function

' The caption picked for a reference with its page, by its place among its kind's captions, from 1; 0 when it isn't there.
Private Function PlaceOf(ByVal given As String) As Long
    Dim v As Variant, n As Long
    For Each v In Split(SKW_FnCaptions(Answer(given, 1)), vbLf)
        n = n + 1
        If Trim$(SKW_TeRx("\s+").Replace(v, " ")) = Answer(given, 2) Then PlaceOf = n: Exit Function
    Next
End Function

' ---------------------------------------------------------------------
' Putting it in
' ---------------------------------------------------------------------
' What the document lacks for this one, in words, or "".
Private Function Lacks(ByVal i As Long, ByVal given As String) As String
    Dim k As Long, v As String, got As String, found As Boolean
    For k = 1 To SKW_FnAsks(i)
        v = Answer(given, k)
        Select Case SKW_XrGet(mRows(i)("asks")(k), "kind")
            Case "style"
                If Not HasStyle(v) Then Lacks = "This document has no style named " & v & "."
            Case "property"
                On Error Resume Next
                Err.Clear
                got = CStr(mDoc.BuiltInDocumentProperties(v).Value)
                found = (Err.Number = 0)
                If Not found Then
                    Err.Clear
                    got = CStr(mDoc.CustomDocumentProperties(v).Value)
                    found = (Err.Number = 0)
                End If
                On Error GoTo 0
                If Not found Then
                    Lacks = "This file has no property named " & v & "."
                ElseIf Len(Trim$(got)) = 0 Then
                    Lacks = "This file has no " & v & " yet. Fill it in under File, Info, then insert it."
                End If
        End Select
        If Len(Lacks) > 0 Then Exit Function
    Next
    If SKW_FnSays(i, "id") = "saved" And Len(mDoc.Path) = 0 Then Lacks = "This document has not been saved yet. Save it once, then insert the date."
End Function

' The text as parts for SKW_RgPutParts: Array(words, "") and Array("", a field's code).
Private Function PartsOf(ByVal t As String) As Collection
    Dim out As New Collection, i As Long, depth As Long, at As Long, c As String
    at = 1
    For i = 1 To Len(t)
        c = Mid$(t, i, 1)
        If c = "{" Then
            If depth = 0 Then
                If i > at Then out.Add Array(Mid$(t, at, i - at), "")
                at = i + 1
            End If
            depth = depth + 1
        ElseIf c = "}" Then
            depth = depth - 1
            If depth = 0 Then out.Add Array("", Trim$(Mid$(t, at, i - at))): at = i + 1
        End If
    Next
    If at <= Len(t) Then out.Add Array(Mid$(t, at), "")
    Set PartsOf = out
End Function

Public Function SKW_FnPut(ByVal i As Long, ByVal given As String) As String
    Dim bad As String, t As String, k As Long, v As String
    If Not SKW_RgStillOpen(mDoc) Then SKW_FnPut = "The document this window was opened for is closed. Close this window and open it again.": Exit Function
    If SKW_FnSays(i, "id") = "ref_page" Then
        mCaps = False                                    ' the captions may have moved since they were listed
        SKW_FnPut = SKW_FnProblem(i, given)
        If Len(SKW_FnPut) = 0 Then SKW_FnPut = SKW_RgPutPage(Answer(given, 1), PlaceOf(given))
        Exit Function
    End If
    bad = SKW_FnProblem(i, given)
    If Len(bad) = 0 Then bad = Lacks(i, given)
    If Len(bad) > 0 Then SKW_FnPut = bad: Exit Function
    t = SKW_FnText(i, given)
    bad = SKW_RgPutParts(mDoc, "Insert a field", PartsOf(t))
    If Len(bad) > 0 Then
        For k = 1 To SKW_FnAsks(i)
            v = SKW_XrGet(mRows(i)("asks")(k), "kind")
            If (v = "style" Or v = "level") And InStr(bad, "nothing to show") > 0 Then bad = "nothing in this document is in " & Answer(given, k) & " yet"
        Next
        SKW_FnPut = "Not put in: " & bad & ". Nothing was changed."
        Exit Function
    End If
    SKW_FnPut = "Put in at the cursor. One Ctrl+Z takes it out."
    If SKW_FnSays(i, "id") = "list_of" Then
        If Not HasCount(SKW_TeRx("[ \-]+").Replace(Answer(given, 1), "_")) Then SKW_FnPut = "Put in at the cursor, but there is nothing to list yet: no " & Answer(given, 1) & " caption here is numbered by Word. One Ctrl+Z takes it out."
    End If
End Function

' Whether a caption in the document counts under this name.
Private Function HasCount(ByVal id As String) As Boolean
    Dim f As Object
    For Each f In mDoc.Fields
        If f.Type = wdFieldSequence Then
            If SKW_TeRx("^\s*SEQ\s+" & id & "(\s|$)", True).Test(f.Code.Text) Then HasCount = True: Exit Function
        End If
    Next
End Function

' Puts in a field picked by what it does: a page number with its total, the heading a page is in, a caption number by chapter, a reference with its page. The effort's list from Stationkeeper; the code is written for you. One Ctrl+Z takes it out.
Public Sub InsertField()
    Dim msg As String
    If Documents.Count = 0 Then SKW_Say "Open a document first.": Exit Sub
    If SKW_IsQuiet() Then Exit Sub
    msg = SKW_FnOpen()
    If Len(msg) > 0 Then SKW_Say msg: Exit Sub
    frmSKWFieldNeed.Show vbModeless
End Sub
