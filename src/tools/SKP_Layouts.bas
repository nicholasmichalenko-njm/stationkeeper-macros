Attribute VB_Name = "SKP_Layouts"
' =====================================================================
' Stationkeeper Tools: Deck Layouts (1.65.0, WM-6 of "His own macros, sorted" on
' claude/stationkeeper-technical-editing-direction.md; his card of 2026-12-23 21:20 MT, "Build all ten, in order").
'   DeckLayouts  opens a window for the deck open in PowerPoint: every layout with its master and how many slides use it, with
'              the totals. Pick a layout to give to slides (all, the ones on another layout, or by number) and tick layouts
'              no slide uses to take out. The changes are made in a copy, as every deck tool does; the open deck is not changed.
' The window (frmSKPLayouts) calls the functions here; the tests call them too.
' =====================================================================
Option Explicit

Private mP As Object
Private mLay As Collection         ' each an Array(master number, layout number, master name, layout name, slides)
Private mTick As Object            ' place in mLay -> True, to take out

Public Function SKP_LyOpen() As String
    Dim i As Long, j As Long, sld As Object, use As Object, k As String, d As Object, n As Long
    Set mLay = New Collection
    Set mTick = CreateObject("Scripting.Dictionary")
    Set mP = SKP_Deck.SKP_Deck()
    If mP Is Nothing Then SKP_LyOpen = SKP_Why(): Exit Function
    Set use = CreateObject("Scripting.Dictionary")
    For Each sld In mP.Slides
        k = sld.CustomLayout.Design.Index & "|" & sld.CustomLayout.Index
        use(k) = use(k) + 1
    Next
    For i = 1 To mP.Designs.Count
        Set d = mP.Designs(i)
        For j = 1 To d.SlideMaster.CustomLayouts.Count
            n = 0
            If use.Exists(i & "|" & j) Then n = use(i & "|" & j)
            mLay.Add Array(i, j, d.Name, d.SlideMaster.CustomLayouts(j).Name, n)
        Next
    Next
End Function

' One line each: "3|Title and Content|Kestrel master|12|0".
Public Function SKP_LyRows() As String
    Dim v As Variant, i As Long, s As String
    For Each v In mLay
        i = i + 1
        s = s & vbLf & i & "|" & Replace(v(3), "|", "/") & "|" & Replace(v(2), "|", "/") & "|" & v(4) & "|" & IIf(mTick.Exists(i), "1", "0")
    Next
    SKP_LyRows = Mid$(s, 2)
End Function

Private Function Num(ByVal n As Long, ByVal one As String) As String
    Num = n & " " & one & IIf(n = 1, "", "s")
End Function

Public Function SKP_LyTotals() As String
    Dim v As Variant, idle As Long
    If mP Is Nothing Then Exit Function
    For Each v In mLay
        If v(4) = 0 Then idle = idle + 1
    Next
    SKP_LyTotals = mP.Name & ": " & Num(mP.Designs.Count, "master") & ", " & Num(mLay.Count, "layout") & ", " & idle & " with no slides, " & Num(mP.Slides.Count, "slide") & "."
End Function

' Only a layout no slide uses can be ticked. Returns False when it is in use.
Public Function SKP_LyTick(ByVal i As Long, ByVal yes As Boolean) As Boolean
    If yes Then
        If mLay(i)(4) > 0 Then Exit Function
        mTick(i) = True
    ElseIf mTick.Exists(i) Then
        mTick.Remove i
    End If
    SKP_LyTick = True
End Function

Public Function SKP_LyTickIdle() As Boolean
    Dim i As Long, all As Boolean
    all = True
    For i = 1 To mLay.Count
        If mLay(i)(4) = 0 And Not mTick.Exists(i) Then all = False
    Next
    mTick.RemoveAll
    If all Then Exit Function
    For i = 1 To mLay.Count
        If mLay(i)(4) = 0 Then mTick(i) = True
    Next
End Function

' "1-3, 7" -> slide numbers. bad: what is wrong with it.
Private Function SlidesIn(ByVal t As String, ByRef bad As String) As Object
    Dim d As Object, v As Variant, a As Long, b As Long, i As Long, s As String
    Set d = CreateObject("Scripting.Dictionary")
    Set SlidesIn = d
    For Each v In Split(Replace(Replace(t, ChrW(8211), "-"), ";", ","), ",")
        s = Replace(Trim$(v), " ", "")
        If Len(s) > 0 Then
            If Not SKW_TeRx("^\d{1,5}(-\d{1,5})?$").Test(s) Then bad = "Type slide numbers such as 1-3, 7.": Exit Function
            a = CLng(Split(s, "-")(0)): b = a
            If InStr(s, "-") > 0 Then b = CLng(Split(s, "-")(1))
            If a < 1 Or b < a Or b > mP.Slides.Count Then bad = "This deck has slides 1 to " & mP.Slides.Count & ".": Exit Function
            For i = a To b
                d(i) = True
            Next
        End If
    Next
    If d.Count = 0 Then bad = "Type slide numbers such as 1-3, 7."
End Function

' The slides to move: which is "all", "on:N" (the ones on layout N) or numbers. Those on the layout already are left out.
Private Function ToMove(ByVal lay As Long, ByVal which As String, ByRef bad As String) As Object
    Dim d As Object, sld As Object, pick As Object, i As Long, yes As Boolean, k As String, onK As String
    Set d = CreateObject("Scripting.Dictionary")
    Set ToMove = d
    bad = ""
    If lay < 1 Then Exit Function
    If which <> "all" And Left$(which, 3) <> "on:" Then
        Set pick = SlidesIn(which, bad)
        If Len(bad) > 0 Then Exit Function
    End If
    If Left$(which, 3) = "on:" Then
        i = Val(Mid$(which, 4))
        If i < 1 Or i > mLay.Count Then bad = "Pick the layout the slides are on now.": Exit Function
        onK = mLay(i)(0) & "|" & mLay(i)(1)
    End If
    For Each sld In mP.Slides
        k = sld.CustomLayout.Design.Index & "|" & sld.CustomLayout.Index
        If which = "all" Then
            yes = True
        ElseIf Len(onK) > 0 Then
            yes = (k = onK)
        Else
            yes = pick.Exists(CLng(sld.SlideIndex))
        End If
        If yes And k <> mLay(lay)(0) & "|" & mLay(lay)(1) Then d(CLng(sld.SlideIndex)) = True
    Next
End Function

' lay: the layout to give (0: none).
Public Function SKP_LyWill(ByVal lay As Long, ByVal which As String) As Long
    Dim bad As String
    If mP Is Nothing Then Exit Function
    SKP_LyWill = ToMove(lay, which, bad).Count + mTick.Count
    If Len(bad) > 0 Then SKP_LyWill = 0
End Function

Public Function SKP_LyHead(ByVal lay As Long, ByVal which As String) As String
    Dim n As Long, bad As String, s As String
    If mP Is Nothing Then SKP_LyHead = "Open the deck in PowerPoint first, then press Count Again.": Exit Function
    n = ToMove(lay, which, bad).Count
    If Len(bad) > 0 Then SKP_LyHead = bad: Exit Function
    If n > 0 Then s = "give " & Num(n, "slide") & " the layout " & mLay(lay)(3)
    If mTick.Count > 0 Then s = s & IIf(Len(s) > 0, " and ", "") & "take out " & Num(mTick.Count, "layout") & " no slide uses"
    If Len(s) > 0 Then
        SKP_LyHead = "Will " & s & ", in a copy."
    ElseIf lay > 0 Then
        SKP_LyHead = "Those slides have that layout already."
    Else
        SKP_LyHead = "Pick a layout to give to slides, or tick layouts to take out."
    End If
End Function

Public Function SKP_LyChange(ByVal lay As Long, ByVal which As String) As String
    Dim c As Object, msg As String, move As Object, k As Variant, target As Object, i As Long, n As Long, gone As Long, kept As Long, sig As String, was As String
    If SKP_LyWill(lay, which) = 0 Then SKP_LyChange = SKP_LyHead(lay, which): Exit Function
    ' ---- the deck may have changed since it was read
    was = SKP_LyTotals()
    For Each k In mLay
        sig = sig & k(2) & "/" & k(3) & "/" & k(4) & "|"
    Next
    Set move = mTick
    msg = SKP_LyOpen()
    If Len(msg) > 0 Then SKP_LyChange = msg: Exit Function
    For Each k In mLay
        i = Len(k(2) & "/" & k(3) & "/" & k(4) & "|")
        If Left$(sig, i) <> k(2) & "/" & k(3) & "/" & k(4) & "|" Then msg = "x"
        sig = Mid$(sig, i + 1)
    Next
    If Len(sig) > 0 Or Len(msg) > 0 Or was <> SKP_LyTotals() Then SKP_LyChange = "The deck changed since it was read, so nothing was done. Look at the list and press Make the Changes again.": Exit Function
    Set mTick = move
    Set move = ToMove(lay, which, msg)
    msg = SKP_FixCopy(mP, "layouts", "", c)
    If Len(msg) > 0 Then SKP_LyChange = msg: Exit Function
    On Error GoTo Fail
    If move.Count > 0 Then
        Set target = c.Designs(mLay(lay)(0)).SlideMaster.CustomLayouts(mLay(lay)(1))
        For Each k In move.Keys
            SKP_SetLayout c.Slides(k), target
            n = n + 1
        Next
    End If
    For i = mLay.Count To 1 Step -1                 ' from the last, so the numbers before it still hold
        If mTick.Exists(i) And i <> lay Then
            On Error Resume Next
            c.Designs(mLay(i)(0)).SlideMaster.CustomLayouts(mLay(i)(1)).Delete
            If Err.Number = 0 Then gone = gone + 1 Else kept = kept + 1
            Err.Clear
            On Error GoTo Fail
        End If
    Next
    SKP_FinishCopy c
    If n > 0 Then msg = Num(n, "slide") & IIf(n = 1, " has", " have") & " the layout " & mLay(lay)(3) & ". "
    If gone > 0 Then msg = msg & Num(gone, "layout") & " taken out. "
    If kept > 0 Then msg = msg & "PowerPoint kept " & Num(kept, "layout") & ". "
    SKP_LyChange = msg & "The copy is " & Mid$(SKP_LastCopy, InStrRev(SKP_LastCopy, "\") + 1) & ", open now. Your deck is not changed."
    mTick.RemoveAll
    Exit Function
Fail:
    msg = Err.Description
    Resume Give
Give:
    On Error Resume Next
    c.Close
    Kill SKP_LastCopy
    SKP_LyChange = "PowerPoint stopped (" & msg & "), so the copy was thrown away. Your deck is not changed."
End Function

' Lists every slide layout of the deck open in PowerPoint with its master and how many slides use it. Give a layout to all slides, the slides on another layout or slides by number, and take out layouts no slide uses. The changes are made in a copy; the open deck is not changed.
Public Sub DeckLayouts()
    Dim msg As String
    If SKW_IsQuiet() Then Exit Sub
    msg = SKP_LyOpen()
    If Len(msg) > 0 Then SKW_Say msg: Exit Sub
    frmSKPLayouts.Show vbModeless
End Sub
