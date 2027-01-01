Attribute VB_Name = "SKP_TeWindow"
' =====================================================================
' Stationkeeper Tools for PowerPoint: the Technical Edit window (1.72.0; LD-3 of claude/stationkeeper-technical-editing-direction.md,
' "Large PowerPoint decks", with Stationkeeper 4.367.0). His cards of 2026-12-28: "Technical editing in one pass", "A window
' beside PowerPoint", "A comment per slide, plus a list", "Same rules, with a Slides switch".
'   DeckTechnicalEdit   the Word window's form (frmSKWTechEdit) for the deck open in PowerPoint: a row for each kind of edit
'                       with how many were found, fixed and left; a row opens to its places, each with its slide.
' Writing: the Word window's rules (SKP_TeDeck reads the deck and runs them), those whose Slides is Yes. Speaker Notes: the
' same, for the notes. Format: the deck checks that have a fix (SKP_TeFormat). They take minutes on a large deck, so each is
' read when it is picked and Check is pressed, or all at once. By Hand: what Copy Review found in this deck that no macro fixes, found again by its words,
' and what the deck checks only report.
' The first Fix saves one copy beside the deck and every fix goes into it (SKP_TeCopy); the deck itself is never changed.
' What was found, fixed and left goes back to the app in tech_edit_word.json: counts only, never the deck's words.
' =====================================================================
Option Explicit

Private Const NOT_ON_SLIDES As String = "|keep_together|xref_broken|xref_error|xref_stale|xref_mismatch|xref_typed|xref_range_ends|xref_range|xref_range_word|"
Private Const PLAIN As String = "|spaces|space_punct|quotes|feet_inches|quote_punct|list_punct|unit_space|unit_power|dash_break|range_dash|eg_comma|list_lead|"
Private Const SHOWN As Long = 300

Private mDeck As Object             ' the deck the list is for: the one opened, then its copy
Private mIsCopy As Boolean          ' mDeck is the copy the fixes go into
Private mItems As Collection        ' each a Dictionary: kind, rule, hand, box, at, raw, fix, words, sup, ticked, gone, done
Private mSeen As Object             ' kind -> the most places seen of it
Private mNames As Object            ' kind -> its name. "n:" & rule in the notes, rule & "#" by hand
Private mLeft As Object
Private mOrder As Collection
Private mEntry As Object            ' the app's entry for this deck, or Nothing, and the name it has there
Private mEntryName As String
Private mDraftId As String
Private mReported As Boolean
Private mData As String
Private mMissed As Long
Private mRead As Object             ' the checks read (SKP_TmSource) -> why one has nothing to go by, or ""
Private mPrev As Object             ' what the report said of a Format kind not read yet, as it was written
Private mPending As Collection      ' changes not in the list yet, because Excel has it open
Private mEarlier As String
Private mHalf As Boolean            ' the last reading stopped before its end: its counts are not told to the app
Private mWin As Object              ' the window
Private mBySlide As Object          ' slide id -> its boxes

' ---------------------------------------------------------------------
' Making the list
' ---------------------------------------------------------------------
Private Sub AddKind(ByVal k As String, ByVal nm As String)
    If mNames.Exists(k) Then Exit Sub
    mNames(k) = nm
    mOrder.Add k
    mLeft(k) = 0
    If Not mSeen.Exists(k) Then mSeen(k) = 0
End Sub

Private Function KindName(ByVal rule As String) As String
    Dim v As Variant
    If rule = "heading_case" Then KindName = "Slide title case": Exit Function
    For Each v In Split(SKW_TE_KINDS, "|")
        If Left$(v, Len(rule) + 1) = rule & "=" Then KindName = Mid$(v, Len(rule) + 2): Exit Function
    Next
    KindName = rule
End Function

Private Function AddItem(ByVal kind As String, ByVal rule As String, ByVal hand As Boolean, ByVal box As Long, ByVal at As Long, ByVal raw As String, _
                         ByVal fixTo As String, ByVal words As String, ByVal sup As Long) As Object
    Dim x As Object
    Set x = CreateObject("Scripting.Dictionary")
    x("kind") = kind: x("rule") = rule: x("hand") = hand: x("box") = box: x("at") = at: x("raw") = raw: x("fix") = fixTo
    x("words") = words: x("sup") = sup: x("src") = "": x("title") = "": x("near") = False: x("ticked") = False: x("gone") = False: x("done") = False
    mItems.Add x
    mLeft(kind) = mLeft(kind) + 1
    Set AddItem = x
End Function

' Opens the list for the deck open in PowerPoint. Returns a line for the window, or why it could not.
Public Function SKP_TwOpen() As String
    Dim p As Object
    Set mNames = Nothing: Set mOrder = Nothing
    Set p = SKP_Deck.SKP_Deck()
    If p Is Nothing Then SKP_TwOpen = SKP_Why(): Exit Function
    SKP_TwOpen = SKP_TcWhyNot(p)
    If Len(SKP_TwOpen) > 0 Then Exit Function
    Set mDeck = p
    Set mSeen = CreateObject("Scripting.Dictionary")
    Set mPending = New Collection
    Set mItems = Nothing
    Set mRead = CreateObject("Scripting.Dictionary")
    Set mPrev = CreateObject("Scripting.Dictionary")
    mData = SKW_XsDataDir(p)
    ReadEntries True
    ' an edited copy that Copy Review read as a draft is a deck of its own: its fixes go into a new copy
    mIsCopy = SKP_TcIsCopy(p.Name) And Not (Not mEntry Is Nothing And StrComp(mEntryName, p.Name, vbTextCompare) = 0)
    mEarlier = ""
    If Not mIsCopy Then mEarlier = SKP_TcEarlier(p)
    SKP_TwOpen = Scan()
    If mReported Then WriteReport
End Function

Private Function Scan() As String
    Dim v As Variant, x As Object, k As String, rule As String, nm As String, found As Collection, kk As Variant, b As Object, was As Collection, it As Object
    Set was = mItems
    Set mItems = New Collection
    Set mNames = CreateObject("Scripting.Dictionary")
    Set mLeft = CreateObject("Scripting.Dictionary")
    Set mOrder = New Collection
    mMissed = 0
    mHalf = True
    SKW_ProgressTitle "Deck technical edit"
    On Error GoTo Fail
    Set found = SKP_TdFind(mDeck, mMissed)
    Set SKW_TeDeck = mDeck
    For Each v In Split(SKW_TE_KINDS, "|")
        rule = Split(v, "=")(0)
        If InStr(NOT_ON_SLIDES, "|" & rule & "|") = 0 Then
            If SKW_TeRuleOn(rule) Then AddKind rule, KindName(rule)
        End If
    Next
    For Each x In found
        rule = x("rule")
        Set b = SKP_TdBoxes()(x("box"))
        k = rule: nm = KindName(rule)
        If x("hand") Then
            k = rule & "#": nm = "Banned phrases to reword"
        ElseIf b("in") = "notes" Then
            k = "n:" & rule
        End If
        AddKind k, nm
        Set it = AddItem(k, rule, x("hand"), x("box"), x("at"), x("raw"), x("fix"), x("words"), x("sup"))
        If SKW_TnCopy(x, it) = 0 Then mLeft(k) = mLeft(k) - 1     ' another spelling for the place before (people's names)
    Next
    For Each kk In Split(SKP_TM_FIX, "|")
        AddKind CStr(Split(kk, "=")(0)), CStr(Split(kk, "=")(1))
    Next
    ByHand
    Set SKW_TeDeck = Nothing
    KeepFormat was
    SKW_Status ""
    SKW_ProgressDone
    For Each kk In mSeen.Keys                             ' fixed in the notes before this window was opened: their line stays
        If Left$(kk, 2) = "n:" And mSeen(kk) > 0 Then AddKind CStr(kk), KindName(Mid$(kk, 3))
    Next
    mHalf = False
    Scan = LeftLine()
    Exit Function
Fail:
    Scan = "The deck could not be read to its end (" & Err.Description & "), so this list is not complete."
    On Error Resume Next
    KeepFormat was                                        ' what the format checks found is not lost with the words
    Set SKW_TeDeck = Nothing
    SKW_Status ""
    SKW_ProgressDone
End Function

' The places the format checks read before are not read again with the words: they go back on the list, once.
Private Sub KeepFormat(ByRef was As Collection)
    Dim x As Object, from1 As Collection
    If was Is Nothing Then Exit Sub
    Set from1 = was
    Set was = Nothing
    For Each x In from1
        If Len(x("src")) > 0 Then KeepItem x
    Next
End Sub

Private Function LeftLine() As String
    Dim k As Variant, n As Long, left1 As Long, t As Long
    For Each k In mOrder
        If mLeft(k) > mSeen(k) Then mSeen(k) = mLeft(k)
        left1 = left1 + mLeft(k)
        If mLeft(k) > 0 Then n = n + 1
    Next
    t = SKP_TwTicked()
    LeftLine = IIf(left1 = 0, "Nothing left to do" & IIf(Unread() > 0, " in what was checked.", "."), left1 & " place(s) left in " & n & " kind(s) on " & mDeck.Slides.Count & " slides. " & _
        IIf(t = 0, "Nothing is ticked.", t & " ticked."))
    If Unread() > UBound(Split(SKP_TM_FIX, "|")) + 1 Then
        LeftLine = LeftLine & " Format is not checked yet: pick All Format Checks and press Check."
    ElseIf Unread() > 0 Then                               ' 1.74.0 (D89): some of it is
        LeftLine = LeftLine & " " & Unread() & " of the format checks " & IIf(Unread() = 1, "is", "are") & " not done yet: pick All Format Checks and press Check."
    End If
End Function

' ---------------------------------------------------------------------
' Format: the deck checks, read when asked for
' ---------------------------------------------------------------------
Private Function IsFormat(ByVal k As String) As Boolean
    IsFormat = (Left$(k, 5) = "deck:")
End Function

' How many Format reads are still to do.
Private Function Unread() As Long
    Dim v As Variant
    For Each v In Split(SKP_TM_FIX, "|")
        If Not mRead.Exists(Split(v, "=")(0)) Then Unread = Unread + 1
    Next
    If Not mRead.Exists("hand") Then Unread = Unread + 1
End Function

Private Sub KeepItem(ByVal x As Object)
    AddKind x("kind"), SKP_TmName(x("kind"))
    mItems.Add x
    mLeft(x("kind")) = mLeft(x("kind")) + 1
End Sub

' Reads one check again (or for the first time): its places before are forgotten.
Private Sub ReadOne(ByVal src As String)
    Dim keep As Collection, x As Object, r As Variant, why As String, k As Variant, byKey As Object, id As String, sld As Object, n As Long
    If mRead.Exists(src) Then mRead.Remove src             ' were it to stop here, it is not checked
    Set keep = mItems
    Set mItems = New Collection
    For Each x In keep
        If x("src") <> src Then mItems.Add x
    Next
    For Each k In mOrder
        If IsFormat(k) Then
            If SKP_TmSource(k) = src Then mLeft(k) = 0
        End If
    Next
    SKW_Status "Checking " & LCase$(IIf(src = "hand", "what is left by hand", SKP_TmName(src))) & "..."
    Set byKey = CreateObject("Scripting.Dictionary")
    For Each r In SKP_TmRead(mDeck, src, why)
        id = r(0) & "|" & r(1) & "|" & r(2)
        If byKey.Exists(id) And r(4) Then                  ' the fix does them together, so they are one place
            Set x = byKey(id)
            If Len(x("words")) < 200 And InStr(x("words"), r(3)) = 0 Then x("words") = x("words") & "; " & SKW_TeOneLine(r(3))
        Else
            AddKind CStr(r(0)), SKP_TmName(r(0))
            Set x = AddItem(CStr(r(0)), CStr(r(0)), Not r(4), 0, 0, "", "", SKW_TeOneLine(CStr(r(3))), -1)
            x("src") = src: x("where") = r(1): x("name") = r(2): x("slide") = 0: x("sid") = 0: x("shape") = 0
            If r(1) Like "Slide #*" Or r(1) Like "Notes #*" Then
                n = CLng(Mid$(r(1), 7))
                Set sld = mDeck.Slides(n)
                x("slide") = n: x("sid") = sld.SlideID
                x("title") = SKP_SlideTitleOf(sld)
            End If
            Set byKey(id) = x
        End If
    Next
    mRead(src) = why
    For Each k In mOrder
        If mLeft(k) > mSeen(k) Then mSeen(k) = mLeft(k)
    Next
End Sub

' Reads a kind's check, or every one. Returns the window's line.
Private Function ReadFormat(ByVal kind As String) As String
    Dim v As Variant
    SKW_ProgressTitle "Deck technical edit"
    On Error GoTo Fail
    If kind = "deck:all" Then
        For Each v In Split(SKP_TM_FIX, "|")
            ReadOne CStr(Split(v, "=")(0))
        Next
        ReadOne "hand"
    Else
        ReadOne SKP_TmSource(kind)
    End If
    ReadFormat = LeftLine()
Finish:
    SKW_Status ""
    SKW_ProgressDone
    Exit Function
Fail:
    ReadFormat = "PowerPoint stopped the check (" & Err.Description & "). Pick it and press Check to try again."
    Resume Finish
End Function

' What the window's button says for the kind that is open: Check for one not read yet.
Public Function SKP_TwAgainWord(ByVal kind As String) As String
    SKP_TwAgainWord = "Check Again"
    If mRead Is Nothing Or Not IsFormat(kind) Then Exit Function
    If kind = "deck:all" Then SKP_TwAgainWord = "Check": Exit Function
    If Not mRead.Exists(SKP_TmSource(kind)) Then SKP_TwAgainWord = "Check"
End Function

' The where a place has now: slides moved by hand since keep their own number inside PowerPoint.
Private Function WhereNow(ByVal x As Object) As String
    Dim sld As Object
    WhereNow = x("where")
    If x("sid") = 0 Then Exit Function
    On Error Resume Next
    Set sld = mDeck.Slides.FindBySlideID(x("sid"))
    On Error GoTo 0
    If Not sld Is Nothing Then WhereNow = Left$(x("where"), 6) & sld.SlideIndex
End Function

' Fixes the ticked places of every Format kind. Returns how many are gone; tried: how many were ticked. msg: what stopped.
Private Function FixFormat(ByRef tried As Long, ByRef msg As String) As Long
    Dim v As Variant, kind As String, x As Object, only As Object, said As String, r As Variant, n As Long, before As Long, sld As Object, sid As Long, ttl As String
    For Each v In Split(SKP_TM_FIX, "|")
        kind = Split(v, "=")(0)
        Set only = CreateObject("Scripting.Dictionary")
        n = 0
        For Each x In mItems
            If x("ticked") And x("kind") = kind Then only(WhereNow(x) & "|" & x("name")) = 1: n = n + 1
        Next
        If n > 0 Then
            tried = tried + n
            before = mLeft(kind)
            SKW_Status "Fixing " & LCase$(SKP_TmName(kind)) & "..."
            For Each r In SKP_TmFix(mDeck, kind, only, said)
                sid = 0: ttl = ""
                If r(0) Like "Slide #*" Or r(0) Like "Notes #*" Then
                    Set sld = mDeck.Slides(CLng(Mid$(r(0), 7)))
                    sid = sld.SlideID: ttl = SKP_SlideTitleOf(sld)
                End If
                mPending.Add Array(sid, ttl, r(0), SKP_TmName(kind), SKW_TeOneLine(CStr(r(1))), SKW_TeOneLine(CStr(r(2))), "Format")
            Next
            If Len(said) > 0 Then msg = msg & " " & SKP_TmName(kind) & ": " & said
            ReadOne kind                                    ' what is left is what the check still finds
            If before > mLeft(kind) Then FixFormat = FixFormat + IIf(before - mLeft(kind) > n, n, before - mLeft(kind))
        End If
    Next
End Function

' ---------------------------------------------------------------------
' By Hand: the app's findings, found again by their words
' ---------------------------------------------------------------------
Private Function NormOf(ByVal b As Object) As String
    If Not b.Exists("norm") Then b("norm") = SKW_TeNorm(Replace(b("text"), vbCr, " "))
    NormOf = b("norm")
End Function

' Among boxes, the one that holds what: the app's own place first, then the first of all. 0 when none does.
Private Function BoxWith(ByVal boxes As Object, ByVal what As String, ByVal o As Object) As Long
    Dim b As Object, first As Long
    If Len(what) = 0 Then Exit Function
    For Each b In boxes
        If InStr(NormOf(b), what) > 0 Then
            If CStr(b("shape")) = SKW_TeGet(o, "shape") And b("in") = SKW_TeGet(o, "in") And (b("in") <> "table" Or _
                (b("row") = Val(SKW_TeGet(o, "row")) And b("col") = Val(SKW_TeGet(o, "col")))) Then BoxWith = b("n"): Exit Function
            If first = 0 Then first = b("n")
        End If
    Next
    BoxWith = first
End Function

Private Function BoxFor(ByVal o As Object) As Long
    Dim s As String, hit As String, here As Object, n As Long
    s = SKW_TeNorm(SKW_TeGet(o, "sentence")): hit = SKW_TeNorm(SKW_TeGet(o, "hit"))
    If mBySlide.Exists(SKW_TeGet(o, "slide_id")) Then
        Set here = mBySlide(SKW_TeGet(o, "slide_id"))
        n = BoxWith(here, s, o)
        If n = 0 And Len(s) > 50 Then                       ' part of it was edited
            n = BoxWith(here, Left$(s, 40), o)
            If n = 0 Then n = BoxWith(here, Right$(s, 40), o)
            If n > 0 And Len(hit) > 0 Then
                If InStr(NormOf(SKP_TdBoxes()(n)), hit) = 0 Then n = 0     ' the words themselves are gone
            End If
        End If
        If n = 0 And Len(s) = 0 Then n = BoxWith(here, hit, o)
    End If
    If n = 0 Then n = BoxWith(SKP_TdBoxes(), IIf(Len(s) > 0, s, hit), o)   ' the slide was made again, or its words moved
    BoxFor = n
End Function

Private Sub ByHand()
    Dim o As Object, b As Object, rule As String, k As String, hit As String, sent As String, words As String, n As Long, at As Long, from1 As Long, x As Object
    Set mBySlide = CreateObject("Scripting.Dictionary")
    If mEntry Is Nothing Then Exit Sub
    If Not mEntry.Exists("open") Then Exit Sub
    If TypeName(mEntry("open")) <> "Collection" Then Exit Sub
    For Each b In SKP_TdBoxes()
        If Not mBySlide.Exists(CStr(b("sid"))) Then mBySlide.Add CStr(b("sid")), New Collection
        mBySlide(CStr(b("sid"))).Add b
    Next
    SKW_Status "Finding Copy Review's places..."
    For Each o In mEntry("open")
        rule = SKW_TeGet(o, "rule")
        If Len(rule) > 0 Then
            If SKW_TeRuleOn(rule) Then
                k = rule & "#"
                AddKind k, IIf(Len(SKW_TeGet(o, "title")) > 0, SKW_TeGet(o, "title"), rule)
                hit = SKW_TeGet(o, "hit"): sent = SKW_TeGet(o, "sentence")
                words = SKW_TeOneLine(Left$(IIf(Len(sent) > 0, sent, hit), 160))
                If Len(SKW_TeGet(o, "fix")) > 0 Then words = words & "  (" & SKW_TeOneLine(SKW_TeGet(o, "fix")) & ")"
                If Len(sent) = 0 And Len(hit) = 0 Then
                    Set x = AddItem(k, rule, True, 0, 0, "", "", IIf(SKW_TeGet(o, "in") = "picture", "In a picture", IIf(SKW_TeGet(o, "in") = "chart", "In a chart", "On this slide")) & _
                        ": see it in Copy Review", -1)
                    x("slide") = Val(SKW_TeGet(o, "slide")): x("sid") = Val(SKW_TeGet(o, "slide_id")): x("shape") = Val(SKW_TeGet(o, "shape"))
                ElseIf SKW_TeGet(o, "in") = "chart" Or SKW_TeGet(o, "in") = "picture" Then
                    Set x = AddItem(k, rule, True, 0, 0, "", "", "In a " & SKW_TeGet(o, "in") & ": " & words, -1)
                    x("slide") = Val(SKW_TeGet(o, "slide")): x("sid") = Val(SKW_TeGet(o, "slide_id")): x("shape") = Val(SKW_TeGet(o, "shape"))
                Else
                    n = BoxFor(o)
                    If n = 0 Then
                        Set x = AddItem(k, rule, True, 0, 0, hit, "", "Not in the deck any more: " & words, -1)
                        x("gone") = True: x("slide") = Val(SKW_TeGet(o, "slide"))
                        mLeft(k) = mLeft(k) - 1
                    Else
                        Set b = SKP_TdBoxes()(n)
                        from1 = 0
                        If Len(sent) > 0 Then from1 = InStr(1, b("text"), Left$(sent, 40), vbTextCompare)
                        at = 0
                        If Len(hit) > 0 Then at = InStr(IIf(from1 > 0, from1, 1), b("text"), hit, vbTextCompare)
                        If at > 0 Then
                            AddItem k, rule, True, n, at - 1, Mid$(b("text"), at, Len(hit)), "", words, -1
                        Else
                            AddItem k, rule, True, n, 0, "", "", words, -1
                        End If
                    End If
                End If
            End If
        End If
    Next
    CountGone
End Sub

' Found holds what the app found, so what is not there any more counts as fixed.
Private Sub CountGone()
    Dim x As Object, n As Object, k As Variant
    Set n = CreateObject("Scripting.Dictionary")
    For Each x In mItems
        If x("hand") And x("rule") <> "banned" Then n(x("kind")) = n(x("kind")) + 1
    Next
    For Each k In n.Keys
        If n(k) > mSeen(k) Then mSeen(k) = n(k)
    Next
End Sub

' ---------------------------------------------------------------------
' The two files the app and the window share
' ---------------------------------------------------------------------
' The app's entry for this deck: under its own name, else the deck's it was copied from. first: the window is being opened,
' so what was found and fixed before counts too.
Private Sub ReadEntries(ByVal first As Boolean)
    Dim drafts As Object, k As Variant, newer As Boolean, e As Object, x As Object, st As String, hit As Long, one As Long, rule As String, n As Long
    Set mEntry = Nothing
    mReported = False
    st = SKP_TcStem(mDeck.Name)
    mEntryName = st & ".pptx"
    Set drafts = SKW_TeDrafts(mData, SKW_TE_OPEN, newer)
    If Not drafts Is Nothing Then
        For Each k In drafts.Keys
            If TypeName(drafts(k)) = "Dictionary" Then
                one = 0
                If StrComp(CStr(k), mDeck.Name, vbTextCompare) = 0 Then
                    one = 3
                ElseIf StrComp(SKW_TeGet(drafts(k), "copy"), mDeck.Name, vbTextCompare) = 0 Then
                    one = 2
                ElseIf SKP_TcIsCopy(mDeck.Name) And StrComp(CStr(k), st & ".pptx", vbTextCompare) = 0 Then
                    one = 1
                End If
                If one > hit Then hit = one: Set mEntry = drafts(k): mEntryName = CStr(k)
            End If
        Next
    End If
    If Not mEntry Is Nothing Then mDraftId = SKW_TeGet(mEntry, "draft") Else mDraftId = ""
    Set drafts = SKW_TeDrafts(mData, SKW_TE_WORD, newer)
    If drafts Is Nothing Then Exit Sub
    For Each k In drafts.Keys
        If StrComp(CStr(k), mEntryName, vbTextCompare) = 0 And TypeName(drafts(k)) = "Dictionary" Then Set e = drafts(k)
    Next
    If e Is Nothing Then Exit Sub
    mReported = True
    If Not first Then Exit Sub
    If SKW_TeGet(e, "draft") <> mDraftId Then Exit Sub
    If Not e.Exists("kinds") Then Exit Sub
    If TypeName(e("kinds")) <> "Collection" Then Exit Sub
    For Each x In e("kinds")
        rule = SKW_TeGet(x, "rule")
        If Len(rule) > 0 Then
            n = CLng(Val(SKW_TeGet(x, "notes")))
            If IsFormat(rule) Then mPrev(rule & IIf(LCase$(SKW_TeGet(x, "hand")) = "true", "#", "")) = "{""rule"": " & SKW_TeQ(rule) & ", ""found"": " & CLng(Val(SKW_TeGet(x, "found"))) & _
                ", ""fixed"": " & CLng(Val(SKW_TeGet(x, "fixed"))) & ", ""left"": " & CLng(Val(SKW_TeGet(x, "left"))) & ", ""hand"": " & IIf(LCase$(SKW_TeGet(x, "hand")) = "true", "true", "false") & "}"
            If LCase$(SKW_TeGet(x, "hand")) = "true" Then
                mSeen(rule & "#") = CLng(Val(SKW_TeGet(x, "found")))
            ElseIf IsFormat(rule) Then
                mSeen(rule) = CLng(Val(SKW_TeGet(x, "found")))
            Else
                mSeen(rule) = CLng(Val(SKW_TeGet(x, "found"))) - n
                If n > 0 Then mSeen("n:" & rule) = n
            End If
        End If
    Next
End Sub

' Counts only: a rule's places on slides and in notes together, with how many of those found were in notes.
Private Sub WriteReport()
    Dim k As Variant, s As String, n As Long, f1 As Long, l1 As Long
    If mHalf Then Exit Sub
    For Each k In mOrder
        If IsFormat(k) And Not mRead.Exists(SKP_TmSource(k)) Then
            If mPrev.Exists(k) Then s = s & IIf(Len(s) > 0, ", ", "") & mPrev(k)     ' not read this time: as it was
        ElseIf Left$(k, 2) <> "n:" Then
            f1 = mSeen(k): l1 = mLeft(k): n = 0
            If mNames.Exists("n:" & k) Then n = mSeen("n:" & k): f1 = f1 + n: l1 = l1 + mLeft("n:" & k)
            s = s & IIf(Len(s) > 0, ", ", "") & "{""rule"": " & SKW_TeQ(Replace(k, "#", "")) & ", ""found"": " & f1 & ", ""fixed"": " & (f1 - l1) & _
                ", ""left"": " & l1 & IIf(n > 0, ", ""notes"": " & n, "") & ", ""hand"": " & IIf(Right$(k, 1) = "#", "true", "false") & "}"
        End If
    Next
    If SKW_TeWriteEntry(mData, mEntryName, mDraftId, "PowerPoint", s) Then mReported = True
End Sub

' ---------------------------------------------------------------------
' What the window shows
' ---------------------------------------------------------------------
Private Function GroupOf(ByVal k As String) As String
    If Right$(k, 1) = "#" Then
        GroupOf = "By Hand"
    ElseIf Left$(k, 2) = "n:" Then
        GroupOf = "Speaker Notes"
    ElseIf IsFormat(k) Then
        GroupOf = "Format"
    Else
        GroupOf = "Writing"
    End If
End Function

' One line each, as SKW_TwKinds, with the kind's group last.
Public Function SKP_TwKinds() As String
    Dim k As Variant, a As String, b As String, c As String, d As String, e As String, s As String, g As String
    If mOrder Is Nothing Then Exit Function
    For Each k In mOrder
        g = GroupOf(k)
        s = k & "|" & Replace(mNames(k), "|", "/") & "|" & mSeen(k) & "|" & (mSeen(k) - mLeft(k)) & "|" & mLeft(k) & "|" & IIf(g = "By Hand", "1", "0") & "|" & g & vbLf
        If g = "Format" Then
            If Not mRead.Exists(SKP_TmSource(k)) Then s = k & "|" & mNames(k) & " (not checked yet)||||0|" & g & vbLf
            e = e & s
        ElseIf g = "By Hand" Then
            If mRead.Exists(SKP_TmSource(k)) Or Not IsFormat(k) Then d = d & s
        ElseIf g = "Speaker Notes" Then
            c = c & s
        ElseIf mSeen(k) > 0 Then
            a = a & s
        Else
            b = b & s
        End If
    Next
    If Unread() > 0 Then e = "deck:all|All Format Checks||||0|Format" & vbLf & e
    s = a & b & c & e & d
    If Len(s) > 0 Then SKP_TwKinds = Left$(s, Len(s) - 1)
End Function

Private Function Where1(ByVal x As Object, ByRef num As String) As String
    Dim b As Object
    If x("box") = 0 Then
        num = IIf(x("slide") = 0, "", CStr(x("slide")))
        If Len(x("src")) > 0 And x("slide") = 0 Then
            Where1 = x("where") & ":  "
        ElseIf Len(x("title")) > 0 Then
            Where1 = SKW_TeOneLine(Left$(x("title"), 40)) & IIf(Left$(x("where"), 5) = "Notes", " (speaker notes)", "") & ":  "
        End If
        Exit Function
    End If
    Set b = SKP_TdBoxes()(x("box"))
    num = CStr(b("slide"))
    Where1 = SKW_TeOneLine(Left$(b("title"), 40))
    If b("hidden") Then Where1 = Where1 & " (hidden slide)"
    If b("in") = "table" Then Where1 = Where1 & " (table)"
    Where1 = Trim$(Where1)
    If Len(Where1) > 0 Then Where1 = Where1 & ":  "
End Function

' A kind's places, the first 300: "number|slide|slide's title, words and fix|ticked|1 when it can be ticked".
Public Function SKP_TwItems(ByVal kind As String) As String
    Dim x As Object, s As String, i As Long, n As Long, t As String, num As String, sl As Long, at As Long, last As Long, bySlide As Object, v As Variant
    If mItems Is Nothing Then Exit Function
    Set bySlide = CreateObject("Scripting.Dictionary")      ' in slide order: tables are read after the other words
    For Each x In mItems
        i = i + 1
        If x("kind") = kind And Not x("done") Then
            If x("box") > 0 Then sl = SKP_TdBoxes()(x("box"))("slide") Else sl = x("slide")
            If sl > last Then last = sl
            If Not bySlide.Exists(sl) Then bySlide.Add sl, New Collection
            bySlide(sl).Add i
        End If
    Next
    For sl = 1 To last + 1                                  ' what is on no slide comes last
        If sl > last Then at = 0 Else at = sl
        If bySlide.Exists(at) Then
            For Each v In bySlide(at)
                n = n + 1
                If n > SHOWN Then Exit For
                Set x = mItems(v)
                t = Where1(x, num) & x("words")
                s = s & IIf(n > 1, vbLf, "") & v & "|" & num & "|" & Replace(Replace(t, "|", "/"), vbLf, " ") & "|" & IIf(x("ticked"), "1", "0") & "|" & IIf(x("hand"), "0", "1")
            Next
        End If
        If n > SHOWN Then Exit For
    Next
    SKP_TwItems = s
End Function

Public Function SKP_TwHead(ByVal kind As String) As String
    Dim n As Long
    If mNames Is Nothing Then Exit Function
    If kind = "deck:all" Then SKP_TwHead = "Every format check, one after the other: press Check. On a deck of several hundred slides it takes a few minutes.": Exit Function
    If Not mNames.Exists(kind) Then Exit Function
    n = mLeft(kind)
    If IsFormat(kind) Then
        If Not mRead.Exists(SKP_TmSource(kind)) Then SKP_TwHead = mNames(kind) & ": not checked yet. Press Check.": Exit Function
        If n = 0 And Right$(kind, 1) <> "#" And Len(mRead(SKP_TmSource(kind))) > 0 Then SKP_TwHead = mNames(kind) & ": not checked, because " & mRead(SKP_TmSource(kind)): Exit Function
    End If
    SKP_TwHead = mNames(kind) & IIf(Left$(kind, 2) = "n:", " in speaker notes", "") & ": " & IIf(n = 0, "none left", n & IIf(n = 1, " place", " places"))
    If n > SHOWN Then SKP_TwHead = SKP_TwHead & ", the first " & SHOWN & " shown" & IIf(Right$(kind, 1) = "#", "", "; Tick All ticks every one")
    If Right$(kind, 1) = "#" And n > 0 Then SKP_TwHead = SKP_TwHead & ", to change by hand"
    If Not mItems Is Nothing Then SKP_TwHead = SKP_TwHead & SKW_TnHead(mItems, kind)
End Function

Public Sub SKP_TwTick(ByVal num As Long, ByVal onOff As Boolean)
    If mItems Is Nothing Then Exit Sub
    If num < 1 Or num > mItems.Count Then Exit Sub
    If Not mItems(num)("hand") And Not mItems(num)("done") Then mItems(num)("ticked") = onOff
End Sub

' Tick All: every place of the kind, or none when all were ticked.
Public Sub SKP_TwTickKind(ByVal kind As String)
    Dim x As Object, allOn As Boolean
    If mItems Is Nothing Then Exit Sub
    allOn = True
    For Each x In mItems
        If x("kind") = kind And Not x("hand") And Not x("done") And Not x("ticked") And SKW_TnPick(x) = 0 Then allOn = False
    Next
    For Each x In mItems
        If x("kind") = kind And Not x("hand") And Not x("done") And SKW_TnPick(x) = 0 Then x("ticked") = Not allOn
    Next
End Sub

Public Function SKP_TwTicked() As Long
    Dim x As Object
    If mItems Is Nothing Then Exit Function
    For Each x In mItems
        If x("ticked") Then SKP_TwTicked = SKP_TwTicked + 1
    Next
End Function

' Goes to the place's slide in PowerPoint and picks its words (or its shape, where words cannot be picked).
Public Function SKP_TwShow(ByVal num As Long) As String
    Dim x As Object, b As Object, sld As Object, w As Object, sh As Object, tf As Object, n As Long
    If mItems Is Nothing Then Exit Function
    If num < 1 Or num > mItems.Count Then SKP_TwShow = "Pick a place first.": Exit Function
    Set x = mItems(num)
    If x("gone") Then SKP_TwShow = "Its words are not in the deck any more.": Exit Function
    If Not DeckOpen() Then SKP_TwShow = CLOSED(): Exit Function
    On Error GoTo Fail
    If mDeck.Windows.Count = 0 Then SKP_TwShow = "The deck has no window to show it in.": Exit Function
    If x("box") > 0 Then Set b = SKP_TdBoxes()(x("box")): n = b("sid") Else n = x("sid")
    If n = 0 And Len(x("src")) > 0 Then SKP_TwShow = x("where") & " is on no slide of its own: see View > Slide Master.": Exit Function
    On Error Resume Next
    Set sld = mDeck.Slides.FindBySlideID(n)
    On Error GoTo Fail
    If sld Is Nothing Then SKP_TwShow = "Its slide is not in the deck any more. Press Check Again.": Exit Function
    Set w = mDeck.Windows(1)
    w.Activate
    If w.ViewType <> 9 Then w.ViewType = 9                  ' Normal
    w.View.GotoSlide sld.SlideIndex
    SKP_TwShow = "Shown on slide " & sld.SlideIndex & "."
    If b Is Nothing Then
        If Len(x("src")) > 0 Then
            If Len(x("name")) > 0 And Left$(x("where"), 5) <> "Notes" Then
                For Each sh In SKP_Shapes(sld)
                    If sh.Name = x("name") Then sh.Select: Exit For
                Next
            End If
            Exit Function
        End If
        Set sh = SKP_FindShape(mDeck, n, x("shape"))
        If Not sh Is Nothing Then sh.Select
        Exit Function
    End If
    If b("in") = "notes" Then SKP_TwShow = "Slide " & sld.SlideIndex & " is shown. The place is in its speaker notes.": Exit Function
    Set tf = SKP_TdFrame(mDeck, b)
    If tf Is Nothing Then SKP_TwShow = "Slide " & sld.SlideIndex & " is shown, but the words are not there any more. Press Check Again.": Exit Function
    Set sh = SKP_FindShape(mDeck, n, b("shape"))
    If tf.TextRange.Text <> b("text") Then
        sh.Select
        SKP_TwShow = "Slide " & sld.SlideIndex & " is shown. Its words changed since the list was made: press Check Again."
    ElseIf b("in") = "smartart" Or Len(x("raw")) = 0 Then
        sh.Select
    Else
        tf.TextRange.Characters(x("at") + 1, Len(x("raw"))).Select
    End If
    Exit Function
Fail:
    SKP_TwShow = "PowerPoint could not go to it (" & Err.Description & "). Press Check Again."
End Function

' What was not checked and where things are, in plain words.
Public Function SKP_TwNotes() As String
    Dim r As Object, off As Long, s As String, v As Variant, some As Boolean, id As String
    If mDeck Is Nothing Then Exit Function
    If mIsCopy Then
        s = "Fixes go into " & mDeck.Name & ". "
    ElseIf Len(mEarlier) > 0 Then
        s = "An edited copy is beside this deck already: " & mEarlier & ". To go on with it, open it and this window again. "
    Else
        s = "The first Fix saves a copy beside this deck, and every fix goes into it. This deck is not changed. "
    End If
    If Len(mData) = 0 Then
        s = s & "No effort is linked, so passive voice, long sentences, voice and claims were not checked."
    ElseIf mEntry Is Nothing Then
        s = s & "The Stationkeeper app's Copy Review has not read this deck, so passive voice, long sentences, voice and claims were not checked."
    Else
        s = s & "By Hand is from Copy Review of this deck, " & Left$(SKW_TeGet(mEntry, "reviewed"), 16) & "."
    End If
    For Each r In SKW_Rows("Rules")
        If LCase$(SKW_TeGet(r, "tab")) = "writing" Then
            some = True
            id = SKW_TeGet(r, "id")
            If Not r.Exists("slides") Or Len(SKW_TeGet(r, "slides")) > 0 Then
                If InStr(NOT_ON_SLIDES, "|" & id & "|") = 0 And Not (SKW_TeRuleOn(id) And SKW_TeSlidesOn(id)) Then off = off + 1
            End If
        End If
    Next
    If Not some Then
        For Each v In Split(SKW_TE_KINDS, "|")
            id = Split(v, "=")(0)
            If InStr(NOT_ON_SLIDES, "|" & id & "|") = 0 And Not (SKW_TeRuleOn(id) And SKW_TeSlidesOn(id)) Then off = off + 1
        Next
    End If
    If off > 0 Then s = s & " " & off & IIf(off = 1, " writing rule is", " writing rules are") & " off for slides on Rules."
    If mMissed > 0 Then s = s & " " & mMissed & IIf(mMissed = 1, " place", " places") & " could not be read."
    If mNames.Exists("names") Then s = s & SKW_TnNote()
    SKP_TwNotes = s
End Function

' ---------------------------------------------------------------------
' Fix and Check Again
' ---------------------------------------------------------------------
Private Function DeckOpen() As Boolean
    Dim nm As String
    On Error Resume Next
    nm = mDeck.Name
    DeckOpen = (Err.Number = 0 And Len(nm) > 0)
End Function

Private Function CLOSED() As String
    CLOSED = "The deck this list was made for is closed. Close this window and open it again."
End Function

' Check Again: the words of the whole deck, or, with a Format kind open, that check. kind: the one open in the window.
Public Function SKP_TwAgain(Optional ByVal kind As String = "") As String
    If mDeck Is Nothing Then Exit Function
    If Not DeckOpen() Then SKP_TwAgain = CLOSED(): Exit Function
    If IsFormat(kind) Then
        SKP_TwAgain = ReadFormat(kind)
    Else
        ReadEntries False
        SKP_TwAgain = Scan()
    End If
    SKP_TwAgain = SKP_TwAgain & WriteList()
    WriteReport
End Function

' This Is Right (1.77.0): the name at place num is kept as written, for this effort only, and its places leave the list.
Public Function SKP_TwRight(ByVal num As Long) As String
    Dim x As Object, ok As Boolean, goes As Object, i As Long
    If mItems Is Nothing Then Exit Function
    If num < 1 Or num > mItems.Count Then SKP_TwRight = "Pick a place first.": Exit Function
    Set x = mItems(num)
    If Not x.Exists("nkey") Then SKP_TwRight = "This Is Right is for people's names.": Exit Function
    If Not DeckOpen() Then SKP_TwRight = CLOSED(): Exit Function
    SKP_TwRight = SKW_TnKeep(mDeck, x("raw"), ok)
    If Not ok Then Exit Function
    Set goes = SKW_TnGoes(mItems, x("nkey"))
    For Each x In mItems
        i = i + 1
        If goes.Exists(i) And Not x("done") Then
            x("done") = True: x("ticked") = False
            If Not x("more") Then                          ' right as it was: neither left nor fixed
                mLeft(x("kind")) = mLeft(x("kind")) - 1
                mSeen(x("kind")) = mSeen(x("kind")) - 1
            End If
        End If
    Next
    WriteReport
End Function

' Lets go of the deck and its list. PowerPoint cannot quit while they are held.
Public Function SKP_TwForget() As Boolean
    Set mDeck = Nothing
    Set mItems = Nothing
    SKP_TwForget = True
End Function

' A change shown as words: not only marks and spaces.
Private Function IsWords(ByVal x As Object) As Boolean
    Dim re As Object
    If InStr(PLAIN, "|" & x("rule") & "|") = 0 Then IsWords = True: Exit Function
    Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    re.Pattern = "[^A-Za-z0-9]"
    IsWords = (re.Replace(x("raw"), "") <> re.Replace(x("fix"), ""))
End Function

' The ticked places of one box, the last first. Each letter place after a change moves with it, so what is left can still be
' fixed without reading the deck again. skipped: the box's words are not as they were read. close1: another fix took its letters.
Private Sub FixBox(ByVal b As Object, ByVal its As Collection, ByVal all1 As Collection, ByVal log1 As Object, ByRef done As Long, ByRef skipped As Long, ByRef close1 As Long, ByRef refused As Long)
    Dim tf As Object, x As Object, y As Object, arr() As String, i As Long, t As String, want As String, a As Long, z As Long, d As Long, at As Long, isW As Boolean, e As Object, was As String, now1 As String
    Set tf = SKP_TdFrame(mDeck, b)
    If tf Is Nothing Then skipped = skipped + its.Count: Exit Sub
    If tf.TextRange.Text <> b("text") Then skipped = skipped + its.Count: Exit Sub
    ReDim arr(1 To its.Count)
    For i = 1 To its.Count
        arr(i) = Format$(its(i)("at"), "0000000") & "|" & Format$(i, "00000")
    Next
    SKW_TeSortDown arr, 1, its.Count
    For i = 1 To its.Count
        SKW_Step
        Set x = its(CLng(Split(arr(i), "|")(1)))
        t = b("text"): at = x("at")
        If x("near") Or Mid$(t, at + 1, Len(x("raw"))) <> x("raw") Then
            close1 = close1 + 1
        Else
            want = Left$(t, at) & x("fix") & Mid$(t, at + Len(x("raw")) + 1)
            On Error Resume Next
            SKP_TcChange tf, at + 1, x("raw"), x("fix"), x("sup")
            Err.Clear
            b("text") = tf.TextRange.Text
            On Error GoTo 0
            b("norm") = SKW_TeNorm(Replace(b("text"), vbCr, " "))
            If b("text") = t Then
                refused = refused + 1
            Else
                If b("text") <> want Then                    ' PowerPoint did something else: this box is left for Check Again
                    refused = refused + 1
                    skipped = skipped + its.Count - i
                    Exit Sub
                End If
                x("done") = True: x("ticked") = False
                mLeft(x("kind")) = mLeft(x("kind")) - 1
                done = done + 1
                If SKW_TnPick(x) > 0 Then                    ' the other spellings of this place go with it
                    For Each y In mItems
                        If SKW_TnPick(y) = SKW_TnPick(x) Then y("done") = True
                    Next
                End If
                d = Len(x("fix")) - Len(x("raw"))
                For Each y In all1
                    If Not y("done") Then
                        If y("at") >= at + Len(x("raw")) Then
                            y("at") = y("at") + d
                        ElseIf y("at") + Len(y("raw")) > at Then
                            y("near") = True                 ' the change went through it
                        End If
                    End If
                Next
                ' ---- for the comment and the list: whole words, old and new
                SKP_TcWhole t, at + 1, Len(x("raw")), a, z
                was = SKW_TeOneLine(Mid$(t, at + 1 - a, a + Len(x("raw")) + z))
                now1 = SKW_TeOneLine(Mid$(t, at + 1 - a, a) & x("fix") & Mid$(t, at + 1 + Len(x("raw")), z))
                isW = IsWords(x)
                If Not log1.Exists(b("sid")) Then
                    Set e = CreateObject("Scripting.Dictionary")
                    e("lines") = "": e("words") = 0: e("marks") = 0
                    Set log1(b("sid")) = e
                End If
                Set e = log1(b("sid"))
                If isW Then
                    e("words") = e("words") + 1
                    e("lines") = "was: " & was & "; now: " & now1 & IIf(b("in") = "notes", " (speaker notes)", "") & IIf(Len(e("lines")) > 0, vbCr, "") & e("lines")
                Else
                    e("marks") = e("marks") + 1
                End If
                mPending.Add Array(b("sid"), b("title"), WhereWords(b), mNames(x("kind")), was, now1, IIf(isW, "Words", "Marks"))
            End If
        End If
    Next
End Sub

Private Function WhereWords(ByVal b As Object) As String
    Select Case b("in")
        Case "notes": WhereWords = "Speaker notes"
        Case "table": WhereWords = "Table, row " & b("row") & ", column " & b("col")
        Case "smartart": WhereWords = "SmartArt"
        Case Else: WhereWords = IIf(b("istitle"), "Title", "Text")
    End Select
    If b("hidden") Then WhereWords = WhereWords & " (hidden slide)"
End Function

' The changes not in the list yet go into it. Returns "" or a sentence for the window; they are kept for the next time then.
Private Function WriteList() As String
    Dim rows As New Collection, r As Variant, msg As String, sld As Object, n As Long
    If mPending.Count = 0 Then Exit Function
    For Each r In mPending
        Set sld = Nothing
        On Error Resume Next
        Set sld = mDeck.Slides.FindBySlideID(r(0))
        On Error GoTo 0
        n = 0
        If Not sld Is Nothing Then n = sld.SlideIndex
        rows.Add Array(IIf(n = 0, "", n), r(1), r(2), r(3), r(4), r(5), r(6))
    Next
    SKW_Status "Writing the list of changes..."
    msg = SKP_TcList(SKP_TcListPath(mDeck), rows)
    If Len(msg) = 0 Then
        Set mPending = New Collection
    ElseIf msg = "open" Then
        WriteList = " The list of changes is open in Excel, so " & rows.Count & " are not in it yet. Close it and press Check Again."
    Else
        WriteList = " The list of changes could not be written (" & msg & "). Press Check Again to try once more."
    End If
End Function

Public Function SKP_TwFix() As String
    Dim x As Object, y As Object, by1 As Object, rest As Object, log1 As Object, k As Variant, was As Long, msg As String, c As Object, s As String, fresh As Boolean
    Dim done As Long, skipped As Long, close1 As Long, refused As Long, nW As Long, nM As Long, sld As Object, noNote As Long, saved As String, nF As Long, tried As Long, fmtSaid As String, clash As String
    If mItems Is Nothing Or mDeck Is Nothing Then SKP_TwFix = "Nothing is listed yet.": Exit Function
    clash = SKW_TnClashWords(SKW_TnClash(mItems))
    was = SKP_TwTicked()
    If was = 0 And Len(clash) > 0 Then SKP_TwFix = clash: Exit Function
    If was = 0 Then SKP_TwFix = "Tick what to fix first.": Exit Function
    If Not DeckOpen() Then SKP_TwFix = CLOSED(): Exit Function
    SKW_ProgressTitle "Deck technical edit"
    If Not mIsCopy Then
        msg = SKP_TcStart(mDeck, c)
        If Len(msg) > 0 Then SKW_Status "": SKW_ProgressDone: SKP_TwFix = msg: Exit Function
        Set mDeck = c                                       ' the slides and shapes keep their numbers in the copy
        mIsCopy = True
        mEarlier = ""
        fresh = True
    End If
    Set by1 = CreateObject("Scripting.Dictionary")
    Set rest = CreateObject("Scripting.Dictionary")
    Set log1 = CreateObject("Scripting.Dictionary")
    For Each x In mItems
        If x("box") > 0 And Not x("done") Then
            If Not rest.Exists(x("box")) Then rest.Add x("box"), New Collection
            rest(x("box")).Add x
            If x("ticked") Then
                If Not by1.Exists(x("box")) Then by1.Add x("box"), New Collection
                by1(x("box")).Add x
            End If
        End If
    Next
    SKW_Steps was, "Place"
    On Error GoTo Fail
    For Each k In by1.Keys
        FixBox SKP_TdBoxes()(k), by1(k), rest(k), log1, done, skipped, close1, refused
    Next
    nF = FixFormat(tried, fmtSaid)                          ' after the words: a layout can move a shape, not its words
    done = done + nF
Finish:
    On Error Resume Next
    For Each k In log1.Keys
        Set y = log1(k)
        nW = nW + y("words"): nM = nM + y("marks")
        Set sld = Nothing
        Set sld = mDeck.Slides.FindBySlideID(k)
        Err.Clear
        SKP_TcComment sld, y("lines"), y("words"), y("marks")
        If Err.Number <> 0 Then noNote = noNote + 1
    Next
    Err.Clear
    mDeck.Save
    If Err.Number <> 0 Then saved = " PowerPoint could not save the copy (" & Err.Description & "): save it there."
    Err.Clear
    On Error GoTo 0
    s = "Fixed " & done & " of " & was
    If log1.Count > 0 Then s = s & ": " & nW & IIf(nW = 1, " word", " words") & " and " & nM & IIf(nM = 1, " mark", " marks") & " on " & log1.Count & IIf(log1.Count = 1, " slide", " slides")
    If nF > 0 Then s = s & IIf(log1.Count > 0, ", and ", ": ") & nF & IIf(nF = 1, " format place", " format places")
    s = s & "." & IIf(fresh, " They are in " & mDeck.Name & ", open now; the first deck is not changed.", "")
    If Len(msg) > 0 Then s = "PowerPoint stopped the fix (" & msg & "). " & s
    If skipped > 0 Then s = s & " " & skipped & " changed since the list was made, so they were left. Press Check Again."
    If close1 > 0 Then s = s & " " & close1 & IIf(close1 = 1, " stands", " stand") & " where another fix was made. Press Check Again, then fix them."
    If refused > 0 Then s = s & " PowerPoint did not take " & refused & "."
    If tried > nF Then s = s & " " & (tried - nF) & IIf(tried - nF = 1, " format place is", " format places are") & " still found after the fix: see them in the list."
    s = s & fmtSaid
    If Len(clash) > 0 Then s = s & " " & clash
    If noNote > 0 Then s = s & " " & noNote & IIf(noNote = 1, " slide", " slides") & " could not be given a comment; the list has the changes."
    s = s & saved & WriteList()
    WriteReport
    SKW_Status ""
    SKW_ProgressDone
    SKP_TwFix = s
    Exit Function
Fail:
    msg = Err.Description
    Resume Finish
End Function

' ---------------------------------------------------------------------
' The tool
' ---------------------------------------------------------------------

' One window for the technical edit of the deck open in PowerPoint, with the same rules as the Technical Edit window in Word: a row for each kind of edit with how many were found, fixed and left, on the slides and in the speaker notes, each opening to its places with Show, and a By Hand part for what no macro fixes. Tick and press Fix: every fix goes into one copy saved beside the deck, with one comment on each changed slide and a list of all changes. The deck you opened is not changed.
Public Sub DeckTechnicalEdit()
    Dim msg As String
    If SKW_IsQuiet() Then Exit Sub                          ' tests call the functions on their own deck
    msg = SKP_TwOpen()
    If Len(SKP_TwKinds()) = 0 Then SKW_Say msg: Exit Sub
    On Error Resume Next
    Unload mWin                                             ' one still open is for the list before this
    On Error GoTo 0
    SKW_TeForDeck = True                                    ' read once, as the form is made
    Set mWin = New frmSKWTechEdit
    SKW_TeForDeck = False
    mWin.Reload msg
    mWin.Show vbModeless
End Sub
