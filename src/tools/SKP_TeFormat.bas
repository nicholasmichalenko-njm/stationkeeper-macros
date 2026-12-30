Attribute VB_Name = "SKP_TeFormat"
' =====================================================================
' Stationkeeper Tools for PowerPoint: the Technical Edit window's Format group (1.72.0; LD-4 of
' claude/stationkeeper-technical-editing-direction.md, "Large PowerPoint decks").
' The deck checks and fixes are the ones in the menu (SKP_Deck, SKP_Fix, SKP_Tidy). Here a check's report is taken as a list
' of places, and a fix is given the places to do (SKP_Only) and the copy to do them in (SKP_Into).
'   SKP_TmRead   a check's places: each an Array(kind, where, name, words, can be fixed)
'   SKP_TmFix    one kind's ticked places: what was changed, each an Array(where, was, now)
' =====================================================================
Option Explicit

' Kinds with a fix, then what the checks only report (they show under By Hand).
Public Const SKP_TM_FIX As String = "deck:layouts=Slides not on a template layout|deck:fonts=Fonts not on the allowed list|deck:numbers=Slide numbers|deck:footer=Footer and marking|" & _
    "deck:places=Moved or resized placeholders|deck:pictures=Stretched pictures|deck:language=Proofing language|deck:tables=Table style"
Public Const SKP_TM_HAND As String = "deck:layouts#=Slides with no matching template layout|deck:fonts#=Fonts the theme cannot put right|deck:footer#=Slides without the marking|deck:pictures#=Pictures enlarged or cropped|deck:tables#=Tables without a header row|" & _
    "deck:overflow#=Text that does not fit|deck:overlap#=Shapes over template items or text|deck:offslide#=Shapes off the slide|deck:small#=Small text|deck:titles#=Missing and repeated titles|" & _
    "deck:empty#=Empty placeholders|deck:left#=Placeholder words left in|deck:alt#=Alt text|deck:colors#=Colors not in the theme|deck:links#=Links to check|deck:limit#=Slide limit"

Public Function SKP_TmName(ByVal kind As String) As String
    Dim v As Variant
    For Each v In Split(SKP_TM_FIX & "|" & SKP_TM_HAND, "|")
        If Left$(v, Len(kind) + 1) = kind & "=" Then SKP_TmName = Mid$(v, Len(kind) + 2): Exit Function
    Next
    SKP_TmName = kind
End Function

' The read a kind comes from: its own check, or "hand" for the checks that only report.
Public Function SKP_TmSource(ByVal kind As String) As String
    SKP_TmSource = Replace(kind, "#", "")
    If InStr("|" & SKP_TM_FIX, "|" & SKP_TmSource & "=") = 0 Then SKP_TmSource = "hand"
End Function

' Runs one of the menu's checks on p and returns its rows. said: its sentence.
Private Function RowsOf(ByVal p As Object, ByVal what As String, ByRef said As String) As Collection
    Dim keep As Object, errN As Long, errT As String
    Set RowsOf = New Collection
    Set keep = SKP_TestDeck
    Set SKP_TestDeck = p
    Set SKW_Collect = New Collection                       ' the report comes here, not to a document
    On Error GoTo Done
    Select Case what
        Case "numbers": said = SKP_DeckSlideNumberCheck()
        Case "footer": said = SKP_DeckMarkingCheck()
        Case "places": said = SKP_DeckLayoutDriftCheck()
        Case "pictures": said = SKP_DeckPictureCheck()
        Case "tables": said = SKP_DeckTableStyleCheck()
        Case "overflow": said = SKP_DeckTextOverflowCheck()
        Case "overlap": said = SKP_DeckOverlapCheck("-")
        Case "offslide": said = SKP_DeckOffSlideObjects()
        Case "small": said = SKP_DeckSmallText()
        Case "titles": said = SKP_DeckTitlesCheck()
        Case "empty": said = SKP_DeckEmptyPlaceholders()
        Case "left": said = SKP_DeckTextLeftovers()
        Case "alt": said = SKP_DeckAltTextAudit()
        Case "colors": said = SKP_DeckColorCheck()
        Case "links": said = SKP_DeckLinksCheck()
        Case "limit": said = SKP_DeckSlideLimit()
    End Select
    If SKW_Collect.Count > 0 Then Set RowsOf = SKW_Collect(1)(3)
Done:
    errN = Err.Number: errT = Err.Description
    Set SKW_Collect = Nothing
    Set SKP_TestDeck = keep
    If errN <> 0 Then Err.Raise errN, "SKP_TeFormat", errT
End Function

Private Function SlideOf(ByVal v As Variant) As String
    If Len(CStr(v)) = 0 Then SlideOf = "Deck" Else SlideOf = "Slide " & v
End Function

Private Function Some(ByVal s As String) As String
    If Len(s) > 0 Then Some = ": " & s
End Function

' why: a sentence when the check has nothing to go by.
Public Function SKP_TmRead(ByVal p As Object, ByVal src As String, ByRef why As String) As Collection
    Dim out As New Collection, r As Variant, v As Variant, said As String, none As Boolean, foot As Boolean, k As String
    why = ""
    Select Case src
        Case "deck:layouts"
            For Each r In SKP_LayoutPlaces(p)
                out.Add Array(src & IIf(r(3), "", "#"), r(0), r(1), r(2), r(3))
            Next
        Case "deck:fonts"
            For Each r In SKP_FontPlaces(p, none)
                out.Add Array(src & IIf(r(3), "", "#"), r(0), r(1), r(2), r(3))
            Next
            If none Then why = "the standards workbook has no Fonts allowed list"
        Case "deck:language"
            For Each r In SKP_LangPlaces(p, why)
                out.Add Array(src, r(0), r(1), r(2), r(3))
            Next
        Case "deck:numbers"
            For Each r In RowsOf(p, "numbers", said)
                out.Add Array(src, IIf(Len(CStr(r(0))) = 0, r(1), "Slide " & r(0)), "", r(2) & Some(r(3)), True)
            Next
        Case "deck:footer"
            foot = Len(Trim$(SKW_Setting("DeckFooterText", ""))) > 0      ' without one, the fix makes the marking the footer
            For Each r In RowsOf(p, "footer", said)
                If Left$(r(2), 4) = "No """ And foot Then
                    out.Add Array(src & "#", SlideOf(r(0)), "", r(2) & Some(r(3)), False)
                Else
                    out.Add Array(src, SlideOf(r(0)), "", r(2) & Some(r(3)), True)
                End If
            Next
            If out.Count = 0 And Left$(said, 4) = "Set " Then why = "neither DeckFooterText nor DeckMarking is on the Settings sheet"
        Case "deck:places"
            For Each r In RowsOf(p, "places", said)
                out.Add Array(src, SlideOf(r(0)), r(1), r(1) & ": " & r(2) & "  ->  as on its layout", True)
            Next
        Case "deck:pictures"
            For Each r In RowsOf(p, "pictures", said)
                k = src & IIf(r(2) = "Stretched", "", "#")
                out.Add Array(k, SlideOf(r(0)), r(1), r(1) & ": " & r(2) & ", " & r(3), k = src)
            Next
        Case "deck:tables"
            For Each r In RowsOf(p, "tables", said)
                If Len(CStr(r(0))) = 0 Then
                    why = "no DeckTableStyle this deck can use is on the Settings sheet"
                Else
                    k = src & IIf(Left$(r(2), 6) = "Style ", "", "#")
                    out.Add Array(k, SlideOf(r(0)), r(1), r(1) & ": " & r(2), k = src)
                End If
            Next
        Case "hand"
            For Each v In Split("overflow|overlap|offslide|small|titles|empty|left|alt|colors|links|limit", "|")
                k = "deck:" & v & "#"
                For Each r In RowsOf(p, CStr(v), said)
                    Select Case v
                        Case "overflow": out.Add Array(k, SlideOf(r(0)), r(1), r(1) & ": " & r(2) & ", " & r(3) & Some(r(4)), False)
                        Case "overlap": out.Add Array(k, SlideOf(r(0)), r(1), r(1) & " covers " & r(2) & " (" & r(3) & ", " & r(4) & ")", False)
                        Case "offslide", "small": out.Add Array(k, SlideOf(r(0)), r(1), r(1) & ": " & r(2) & ", " & SKW_Excerpt(CStr(r(3)), 60), False)
                        Case "titles": out.Add Array(k, SlideOf(r(0)), "", r(2) & Some(r(3)), False)
                        Case "empty": out.Add Array(k, SlideOf(r(0)), r(1), r(1) & ": " & r(2), False)
                        Case "left"                            ' notes, comments and hidden slides are for the delivery check
                            If r(1) = "Placeholder" Then out.Add Array(k, SlideOf(r(0)), "", r(2), False)
                        Case "alt": out.Add Array(k, SlideOf(r(0)), r(2), r(2) & ": " & r(3), False)
                        Case "colors": out.Add Array(k, SlideOf(r(3)), "", r(0) & " used for " & r(1) & ", " & r(2) & " time(s), here first. Nearest theme color: " & r(4), False)
                        Case "links": If r(4) <> "OK" Then out.Add Array(k, SlideOf(r(0)), r(1), LinkWords(r), False)
                        Case "limit": out.Add Array(k, "Deck", "", r(2) & " slides, " & r(1) & " allowed (" & r(0) & ")", False)
                    End Select
                Next
            Next
    End Select
    Set SKP_TmRead = out
End Function

Private Function LinkWords(ByVal r As Variant) As String
    Dim i As Long
    For i = 1 To UBound(r)
        If Len(CStr(r(i))) > 0 Then LinkWords = LinkWords & IIf(Len(LinkWords) > 0, ", ", "") & SKW_Excerpt(CStr(r(i)), 80)
    Next
End Function

' Fixes one kind's places in the copy c. only: "where|name" of each. said: the fix's own sentence when it stopped.
Public Function SKP_TmFix(ByVal c As Object, ByVal kind As String, ByVal only As Object, ByRef said As String) As Collection
    Dim out As New Collection, keep As Object, rows As Collection, r As Variant, errN As Long, errT As String, s As String
    Set SKP_TmFix = out
    said = ""
    Set keep = SKP_TestDeck
    Set SKP_TestDeck = c
    Set SKP_Into = c
    Set SKP_Only = only
    Set SKW_Collect = New Collection
    On Error GoTo Done
    Select Case kind
        Case "deck:layouts": s = SKP_DeckConformToTemplate("")
        Case "deck:fonts": s = SKP_DeckFontFix("")
        Case "deck:numbers": s = SKP_DeckSlideNumberFix("")
        Case "deck:footer": s = SKP_DeckMarkingFix("")
        Case "deck:places": s = SKP_DeckResetPlaceholders("")
        Case "deck:pictures": s = SKP_DeckPictureAspectFix("")
        Case "deck:language": s = SKP_DeckLanguageFix("")
        Case "deck:tables": s = SKP_DeckTableStyleFix("")
    End Select
    If SKW_Collect.Count = 0 Then
        said = Split(s & vbCr, vbCr)(0)
    Else
        Set rows = SKW_Collect(1)(3)
        For Each r In rows
            Select Case kind
                Case "deck:layouts": If Left$(r(2), 5) <> "(left" And Left$(r(2), 5) <> "(kept" Then out.Add Array(SlideOf(r(0)), r(1), r(2))
                Case "deck:fonts": out.Add Array(r(0), r(1) & ": " & r(4), r(2))
                Case "deck:language": out.Add Array(r(2), r(0) & ": " & r(3), Mid$(Split(s, ".")(0), InStr(s, " set to ") + 8))
                Case "deck:places": out.Add Array(SlideOf(r(0)), r(1) & ": " & Replace(r(2), "Reset: was ", ""), "As on its layout, " & r(3))
                Case "deck:pictures", "deck:tables": out.Add Array(SlideOf(r(0)), r(1) & ": " & r(2), r(3))
                Case Else                                      ' slide numbers and footers: what was done, and what was there
                    If Left$(r(2), 9) <> "Could not" And Left$(r(2), 8) <> "Still no" Then
                        out.Add Array(IIf(Len(CStr(r(0))) = 0, r(1), "Slide " & r(0)), Replace(r(3), "Was ", ""), r(2))
                    End If
            End Select
        Next
    End If
Done:
    errN = Err.Number: errT = Err.Description
    Set SKW_Collect = Nothing
    Set SKP_Only = Nothing
    Set SKP_Into = Nothing
    Set SKP_TestDeck = keep
    If errN <> 0 Then said = errT
End Function
