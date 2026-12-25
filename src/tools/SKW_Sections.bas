Attribute VB_Name = "SKW_Sections"
' =====================================================================
' Stationkeeper Tools: which section of our outline a heading is (1.69.0, open item 274, HT-4;
' claude/stationkeeper-hidden-tags-direction.md).
'   SKW_SectionTags   inside Update Field Codes: a section's hidden tag that was lost goes back on its heading, a heading made
'                     before the tags gets one, and the headings' words are remembered again.
' The tag is a hidden bookmark: _SK and the outline heading's own ID, put on by Make the Setup (the app's sectiontags.py).
' Submission Check in Stationkeeper finds a section by it, whatever the heading is renamed to. The words are kept in document
' variables, as the cross-references are (SKW_RefMemory). Our outline comes with the effort data ("sections", 4.353.0).
' Certain means exactly one heading with the words, and one section of ours. A tag that was there and can't be placed is listed,
' never guessed, and so is one that covers two headings when neither has its words (1.69.1). A tag from another effort is not in our outline, so it is left alone.
' =====================================================================
Option Explicit

Private Const VAR_SECTIONS As String = "SK Sections"
Private Const VOLUME_PROP As String = "StationkeeperSetupPart"

Private Function VolumeOf(ByVal d As Object) As String
    On Error Resume Next
    VolumeOf = CStr(d.CustomDocumentProperties(VOLUME_PROP).Value)
End Function

' id -> its words now, for the sections of this document's volume (every volume, when the document does not say which it is).
Private Function OurSections(ByVal d As Object, ByVal mem As Object) As Object
    Dim out As Object, x As Object, vol As String, one As Boolean, k As Variant, rows As Collection
    Set out = CreateObject("Scripting.Dictionary")
    out.CompareMode = vbTextCompare
    Set rows = SKW_DesignRows("sections")
    vol = VolumeOf(d)
    For Each x In rows
        If Len(vol) > 0 And SKW_XrGet(x, "volume") = vol Then one = True
    Next
    For Each x In rows
        If Not one Or SKW_XrGet(x, "volume") = vol Then out(SKW_XrGet(x, "id")) = SKW_XrGet(x, "words")
    Next
    If rows.Count = 0 Then                         ' effort data from before 4.353.0: what the document remembers
        For Each k In mem.Keys
            out(k) = mem(k)
        Next
    End If
    Set OurSections = out
End Function

' id -> the words the document remembers. Written by a later kit in another form: none.
Private Function Remembered(ByVal d As Object) As Object
    Dim out As Object, v As Variant, f As Variant, i As Long
    Set out = CreateObject("Scripting.Dictionary")
    out.CompareMode = vbTextCompare
    Set Remembered = out
    v = Split(SKW_RfKept(d, VAR_SECTIONS), ChrW(182))
    If UBound(v) < 1 Then Exit Function
    If v(0) <> "1" Then Exit Function
    For i = 1 To UBound(v)
        f = Split(v(i), ChrW(166))
        If UBound(f) >= 1 Then out(f(0)) = f(1)
    Next
End Function

' The heading a tag is on, or Nothing. A tag over several (Enter at its heading's start and a new heading typed there) is on the
' one that has its words, or our outline's; else on the only one that is not another section's. If two or more are left it is not
' guessed: either can be the new one. which: those, for the list.
Private Function HeadOf(ByVal heads As Collection, ByVal r As Object, ByVal words As String, ByVal ourWords As String, ByVal taken As Object, ByRef which As String) As Object
    Dim c As Object, one As Object, byOurs As Object, nAll As Long, n As Long
    which = ""
    If r.StoryType <> wdMainTextStory Then Exit Function
    For Each c In heads
        If r.End >= c("start") And r.Start <= c("stop") And Not (r.Start = c("stop") And r.End > r.Start) And Not (r.End = c("start") And r.End > r.Start) Then
            nAll = nAll + 1
            If nAll = 1 Then Set one = c
            If c("key") = SKW_RfSame(words) Then
                Set HeadOf = c
                Exit Function
            End If
            If byOurs Is Nothing And c("key") = SKW_RfSame(ourWords) Then Set byOurs = c
            If Not taken.Exists(c("start")) Then
                n = n + 1
                If n = 1 Then Set one = c
                If n > 1 Then which = which & " or "
                which = which & ChrW(8220) & SKW_Excerpt(CStr(c("words")), 60) & ChrW(8221)
            End If
        End If
    Next
    If Not byOurs Is Nothing Then
        Set HeadOf = byOurs
    ElseIf nAll = 1 Or n = 1 Then
        Set HeadOf = one
    End If
End Function

' The tag put on a heading and its paragraph mark. On the words alone Word drops it when they are typed over, and an empty one
' ends up on the next heading when the section is moved (tried in Word 16, 2026-12-25, tools/trial_sectiontags.ps1).
Private Sub TagOn(ByVal d As Object, ByVal id As String, ByVal c As Object)
    d.Bookmarks.Add "_SK" & id, d.Range(c("start"), c("stop") + 1)
End Sub

' The only heading with these words, or Nothing. n: how many have them.
Private Function OnlyOne(ByVal heads As Collection, ByVal words As String, ByRef n As Long) As Object
    Dim c As Object, one As Object
    n = 0
    If Len(SKW_RfSame(words)) = 0 Then Exit Function
    For Each c In heads
        If c("key") = SKW_RfSame(words) Then n = n + 1: Set one = c
    Next
    If n = 1 Then Set OnlyOne = one
End Function

Private Function Twins(ByVal our As Object, ByVal words As String) As Long
    Dim k As Variant
    For Each k In our.Keys
        If SKW_RfSame(our(k)) = SKW_RfSame(words) Then Twins = Twins + 1
    Next
End Function

' Puts lost tags back and tags what has none. done gets a row for each put back, leftOver one for each that was there and could
' not be placed. nNew: headings that got their first tag. Returns how many were put back. Only for a document on the effort's template.
Public Function SKW_SectionTags(ByVal d As Object, ByVal done As Collection, ByVal leftOver As Collection, ByRef nNew As Long) As Long
    Dim our As Object, mem As Object, heads As Collection, k As Variant, c As Object, now1 As Object, taken As Object, r As Object
    Dim was As Boolean, n As Long, pass As Long, words As String, s As String, nErr As Long, why As String
    Set mem = Remembered(d)
    Set our = OurSections(d, mem)
    If our.Count = 0 Then Exit Function
    Set now1 = CreateObject("Scripting.Dictionary")
    now1.CompareMode = vbTextCompare
    Set taken = CreateObject("Scripting.Dictionary")
    was = d.Bookmarks.ShowHidden
    On Error GoTo Fail
    d.Bookmarks.ShowHidden = True
    Set heads = SKW_RfHeadings(d)
    For pass = 1 To 2                              ' those that have their tag; then again, when the other sections' headings are known
        For Each k In our.Keys
            If d.Bookmarks.Exists("_SK" & k) And Not now1.Exists(k) Then
                words = our(k)
                If mem.Exists(k) Then words = mem(k)
                Set r = d.Bookmarks("_SK" & k).Range
                Set c = HeadOf(heads, r, words, our(k), taken, s)
                If Not c Is Nothing Then
                    If Not taken.Exists(c("start")) Then taken(c("start")) = True
                    now1(k) = c("words")
                    If r.Start <> c("start") Or r.End <> c("stop") + 1 Then TagOn d, k, c   ' stretched over a new line, or short
                ElseIf pass = 2 And Len(s) > 0 Then
                    now1(k) = words                ' the tag stays as it is
                    leftOver.Add SKW_Row("Section tag", SKW_Page(r), SKW_Excerpt(words, 90), "This section's hidden tag covers more than one heading, and none has its words: " & s & ". It was not guessed. If one of them is this section, give our outline that name in Stationkeeper and run this again")
                End If
            End If
        Next
    Next
    For Each k In our.Keys
        If Not now1.Exists(k) Then
            words = our(k)
            If mem.Exists(k) Then words = mem(k)
            Set c = OnlyOne(heads, words, n)
            If n = 0 And mem.Exists(k) Then        ' renamed in our outline since
                If SKW_RfSame(our(k)) <> SKW_RfSame(words) Then words = our(k): Set c = OnlyOne(heads, words, n)
            End If
            If Not c Is Nothing Then
                If taken.Exists(c("start")) Or Twins(our, words) > 1 Then Set c = Nothing
            End If
            If Not c Is Nothing Then
                TagOn d, k, c
                taken(c("start")) = True
                now1(k) = c("words")
                If mem.Exists(k) Then
                    SKW_SectionTags = SKW_SectionTags + 1
                    done.Add SKW_Row("Section tag, put back", SKW_Page(d.Range(c("start"), c("stop"))), SKW_RfCalled(c), "Submission Check in Stationkeeper knows this section again")
                Else
                    nNew = nNew + 1
                End If
            ElseIf mem.Exists(k) Then
                now1(k) = mem(k)
                If n = 0 Then
                    why = "This section's hidden tag is gone, and no heading has these words now. If the section is still here, Submission Check goes by its words"
                Else
                    why = "This section's hidden tag is gone, and more than one heading or section has these words, so it was not guessed. Submission Check goes by the words"
                End If
                leftOver.Add SKW_Row("Section tag", "", SKW_Excerpt(mem(k), 90), why)
            End If
        End If
    Next
    s = "1"
    For Each k In now1.Keys
        s = s & ChrW(182) & k & ChrW(166) & SKW_RfBare(now1(k))
    Next
    SKW_RfKeep d, IIf(s = "1", "", s), VAR_SECTIONS
    d.Bookmarks.ShowHidden = was
    Exit Function
Fail:
    nErr = Err.Number: why = Err.Description
    On Error Resume Next
    d.Bookmarks.ShowHidden = was
    On Error GoTo 0
    Err.Raise nErr, , why
End Function
