Attribute VB_Name = "SKW_Designs"
' =====================================================================
' Stationkeeper Tools: what the Stationkeeper app hands over about an effort's Quick Parts (1.66.0, open item 269).
' The effort data's part "designs" (designs\designs.json) holds the names of the effort's Word templates, its Quick Parts,
' its table Quick Parts as designs, and Formatting's caption and page number rules. Nothing here changes a document.
'   SKW_DesignSet     all of it, or Nothing
'   SKW_DesignRows    one list of it
'   SKW_OnTemplate    whether a document is on the effort's template, checked two ways, and why not
' =====================================================================
Option Explicit

Public SKW_TestDesigns As Object         ' tests: what the app would hand over

Private Const TPL_NAME As String = "SK Template"

Public Function SKW_DesignSet() As Object
    Dim e As Object
    If Not SKW_TestDesigns Is Nothing Then Set SKW_DesignSet = SKW_TestDesigns: Exit Function
    Set e = SKW_Effort()
    If Not e("ok") Then Exit Function
    If e.Exists("designs") Then Set SKW_DesignSet = e("designs")
End Function

' "captions", "page_numbers", "quick_parts", "table_designs". Empty when there is none.
Public Function SKW_DesignRows(ByVal key As String) As Collection
    Dim z As Object
    Set SKW_DesignRows = New Collection
    Set z = SKW_DesignSet()
    If z Is Nothing Then Exit Function
    If z.Exists(key) Then Set SKW_DesignRows = z(key)
End Function

' Why there are no designs to work from, in words, or "".
Public Function SKW_NoDesigns() As String
    If Not SKW_DesignSet() Is Nothing Then Exit Function
    If SKW_Effort()("ok") Then
        SKW_NoDesigns = "The linked effort's files come from an older Stationkeeper. Open the effort in Stationkeeper 4.344.0 or later once, then try again."
    Else
        SKW_NoDesigns = "No effort is linked. Link this effort's folder first (Stationkeeper Macros, Link an Effort)."
    End If
End Function

Private Function CustomProp(ByVal o As Object, ByVal nm As String) As String
    On Error Resume Next
    CustomProp = Trim$(CStr(o.CustomDocumentProperties(nm).Value))
End Function

' A template's name as the app writes it: no characters a file name can't hold, single spaces.
Private Function Clean(ByVal s As String) As String
    Dim i As Long
    For i = 1 To 9
        s = Replace(s, Mid$("\/:*?""<>|", i, 1), " ")
    Next
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    Clean = LCase$(Trim$(s))
End Function

' The template Word has this document attached to, by the name Stationkeeper gave it, else its file name. "" when there is none
' or it is only Normal. Word answers Normal when the attached template can't be found, so a lost one counts as none.
Public Function SKW_AttachedName(ByVal d As Object) As String
    Dim t As Object, s As String
    On Error Resume Next
    Set t = d.AttachedTemplate
    If t Is Nothing Then Exit Function
    s = CustomProp(t, TPL_NAME)
    If Len(s) = 0 Then
        s = t.Name
        If InStrRev(s, ".") > 1 Then s = Left$(s, InStrRev(s, ".") - 1)
    End If
    If LCase$(s) <> "normal" Then SKW_AttachedName = Trim$(s)
End Function

' His rule, 2026-12-23 22:17 MT: a document takes an update only when it is on the template the update belongs to. Both must say
' so: the template Word has it attached to, and the name kept in the file. The name stays behind when someone attaches another
' template, and the attached one alone may only share a file name.
Public Function SKW_OnTemplate(ByVal d As Object, ByRef why As String) As Boolean
    Dim z As Object, mine As String, att As String, x As Variant, ok As Boolean
    why = SKW_NoDesigns()
    If Len(why) > 0 Then Exit Function
    Set z = SKW_DesignSet()
    If z.Exists("templates") Then
        If z("templates").Count = 0 Then why = "The linked effort has no Word template yet. Make one in Stationkeeper first.": Exit Function
    End If
    att = SKW_AttachedName(d)
    mine = CustomProp(d, TPL_NAME)
    If Len(att) = 0 Then
        why = "This document has no template attached that Word can find."
    ElseIf Len(mine) = 0 Then
        why = "This document is attached to " & att & ", but the file does not name the Stationkeeper template it was made from."
    ElseIf Clean(att) <> Clean(mine) Then
        why = "This document was made from " & mine & " and is attached to " & att & " now."
    Else
        For Each x In z("templates")
            If Clean(CStr(x)) = Clean(att) Then ok = True
        Next
        If Not ok Then why = "This document is on " & att & ", which is not one of the linked effort's templates."
    End If
    SKW_OnTemplate = ok
End Function
