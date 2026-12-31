Attribute VB_Name = "SKW_Output"
' =====================================================================
' Stationkeeper Tools: files to send.
'   MetadataCleanCopy   saves a copy without author, company, template path and other file details
'   PDFWithBookmarks    saves a PDF with bookmarks from the headings and tags for screen readers
' Both leave the open document as it is.
' =====================================================================
Option Explicit

' Saves a copy beside the document ("<name> - clean.docx") with the author, company, last-saved-by, template path, document variables, Stationkeeper's hidden tags and other personal details taken out. An earlier copy is never replaced: the new one is "- clean (2)", and so on. The open document is not changed. Comments and tracked changes stay: run Pre-Delivery Leftovers first.
Public Sub MetadataCleanCopy()
    SKW_Say SKW_MetadataCleanCopy("")
End Sub

' Saves the document as a PDF beside it, with bookmarks from the headings and tags for screen readers, and without the file's personal details. The open document is not changed.
Public Sub PDFWithBookmarks()
    Dim p As String
    p = SKW_DefaultOut(".pdf")
    If Len(p) = 0 Then SKW_Say "Save the document first, so the PDF has a folder to go in.": Exit Sub
    If Not SKW_IsQuiet() Then
        With Application.FileDialog(2)
            .Title = "Save the PDF as"
            .InitialFileName = p
            If .Show <> -1 Then Exit Sub
            p = .SelectedItems(1)
        End With
        If LCase$(Right$(p, 4)) <> ".pdf" Then p = SKW_Stem(p) & ".pdf"
    End If
    SKW_Say SKW_PDFWithBookmarks(p)
End Sub

' "<folder>\<name><suffix>" beside the active document, or "" if it was never saved.
Public Function SKW_DefaultOut(ByVal suffix As String) As String
    Dim d As Object, base As String
    If Documents.Count = 0 Then Exit Function
    Set d = ActiveDocument
    If Len(d.Path) = 0 Or LCase$(Left$(d.FullName, 4)) = "http" Then Exit Function
    base = d.Name
    If InStrRev(base, ".") > 0 Then base = Left$(base, InStrRev(base, ".") - 1)
    SKW_DefaultOut = d.Path & "\" & base & suffix
End Function

' The path, or the first free one beside it: "Volume I - clean.docx", then "Volume I - clean (2).docx" (1.70.0).
Public Function SKW_FreePath(ByVal target As String) As String
    Dim fso As Object, stem As String, ext As String, n As Long, p As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    p = target
    ext = "." & fso.GetExtensionName(target)
    stem = Left$(target, Len(target) - Len(ext))
    n = 1
    Do While fso.FileExists(p)
        n = n + 1
        p = stem & " (" & n & ")" & ext
    Loop
    SKW_FreePath = p
End Function

' The words typed in a document, hidden ones too. What a field shows is left out, since Word brings some up to date as it makes
' the copy: a cross-reference whose target is gone reads differently in the two (1.70.0, seen in Word).
Private Function TypedText(ByVal d As Object) As String
    Dim r As Object, opens As Variant, ends As Variant, i As Long, j As Long, deep As Long, out() As String, n As Long
    Set r = d.Content
    r.TextRetrievalMode.IncludeFieldCodes = True
    r.TextRetrievalMode.IncludeHiddenText = True
    opens = Split(r.Text, Chr$(19))            ' a field: 19, its code, 20, what it shows, 21; one can hold others
    ReDim out(0 To 0)
    For i = 0 To UBound(opens)
        If i > 0 Then deep = deep + 1
        ends = Split(opens(i), Chr$(21))
        For j = 0 To UBound(ends)
            If j > 0 And deep > 0 Then deep = deep - 1
            If deep = 0 Then
                If n > UBound(out) Then ReDim Preserve out(0 To 2 * n)
                out(n) = ends(j)
                n = n + 1
            End If
        Next
    Next
    TypedText = Join(out, "")
End Function

Public Function SKW_MetadataCleanCopy(ByVal target As String) As String
    Dim d As Object, c As Object, v As Variant, n As Long, warn As String, note As String, first As String, i As Long
    If Documents.Count = 0 Then SKW_MetadataCleanCopy = "Open a document first.": Exit Function
    Set d = ActiveDocument
    If Len(target) = 0 Then target = SKW_DefaultOut(" - clean.docx")
    If Len(target) = 0 Then SKW_MetadataCleanCopy = "Save the document first, so the copy has a folder to go in.": Exit Function
    On Error GoTo Fail
    first = target                             ' 1.70.0 (E23): someone may have worked in the earlier copy
    target = SKW_FreePath(first)
    If target <> first Then note = "The earlier copy, " & Mid$(first, InStrRev(first, "\") + 1) & ", is left as it was." & vbCr
    SKW_Status "Making a clean copy..."
    ' A new document from this one, so the open one is never touched. Word takes an open document as it is on the screen,
    ' the words not saved yet too; what is said is what the copy holds (1.70.0, E23).
    Set c = Documents.Add(Template:=d.FullName, Visible:=False)
    If Not d.Saved Then
        If TypedText(c) = TypedText(d) Then
            note = note & "The document has changes that are not saved yet. The copy has them too." & vbCr
        Else
            note = note & "The document has changes that are not saved yet, and the copy may not have them. Save the document and make the copy again." & vbCr
        End If
    End If
    For Each v In Array(4, 8, 9, 14, 15, 16)   ' personal info, properties, template, server properties, policy, content type
        On Error Resume Next
        c.RemoveDocumentInformation v
        On Error GoTo Fail
    Next
    c.RemovePersonalInformation = True
    For i = c.Variables.Count To 1 Step -1
        c.Variables(i).Delete
    Next
    SKW_TagsOut c                              ' 1.69.0 (HT-1)
    n = SKW_TagRows(c).Count
    If n > 0 Then warn = warn & "Some of Stationkeeper's hidden tags could not be taken out of the copy." & vbCr
    On Error Resume Next
    c.AttachedTemplate = ""
    On Error GoTo Fail
    n = SKW_BrokenRefRows(c).Count             ' 1.74.0 (D71)
    If n > 0 Then warn = warn & n & IIf(n = 1, " cross-reference in the copy is", " cross-references in the copy are") & " broken, so the copy can show ""Error! Reference source not found."" where this document still shows the old words. Point " & _
        IIf(n = 1, "it", "them") & " to something here, then make the copy again." & vbCr
    If c.Comments.Count > 0 Then warn = warn & c.Comments.Count & " comment(s) are still in the copy." & vbCr
    If c.Revisions.Count > 0 Then warn = warn & c.Revisions.Count & " tracked change(s) are still in the copy." & vbCr
    c.SaveAs2 FileName:=target, FileFormat:=wdFormatXMLDocument, AddToRecentFiles:=False
    c.Close SaveChanges:=0
    d.Activate
    SKW_Status ""
    SKW_MetadataCleanCopy = "Saved a clean copy: " & target & vbCr & _
        "Taken out: author, last saved by, company, manager and other properties, the template path, document variables, Stationkeeper's hidden tags and personal details." & vbCr & note & _
        IIf(Len(warn) > 0, vbCr & warn & "Run Pre-Delivery Leftovers to see them.", "No comments or tracked changes were in it.")
    Exit Function
Fail:
    SKW_MetadataCleanCopy = "The clean copy could not be made: " & Err.Description
    On Error Resume Next
    If Not c Is Nothing Then c.Close SaveChanges:=0
    d.Activate
End Function

' ---------------------------------------------------------------------
' Stationkeeper's own hidden tags (1.69.0, HT-1 of open item 274): the hidden bookmarks that start with _SK and the file
' properties Stationkeeper wrote. They are for the working document and never go out with it. The app does the same (sktags.py).
' Word's own bookmarks, for the contents and cross-references, are never touched.
' ---------------------------------------------------------------------
Private Function TagNames(ByVal d As Object) As Collection
    Dim c As New Collection, st As Object, b As Object, sh As Boolean, seen As Object, nm As String
    Set seen = CreateObject("Scripting.Dictionary")
    sh = d.Bookmarks.ShowHidden
    d.Bookmarks.ShowHidden = True
    For Each st In SKW_Stories(d)
        For Each b In st.Bookmarks
            nm = b.Name
            If Left$(nm, 3) = "_SK" And Not seen.Exists(nm) Then seen(nm) = True: c.Add nm
        Next
    Next
    d.Bookmarks.ShowHidden = sh
    Set TagNames = c
End Function

Private Function OurProperty(ByVal nm As String) As Boolean
    OurProperty = (Left$(nm, 13) = "Stationkeeper" Or Left$(nm, 11) = "SK Template")
End Function

' A row for each kind of tag, counted, and one for each property. Changes nothing.
Public Function SKW_TagRows(ByVal d As Object) As Collection
    Dim c As New Collection, v As Variant, nPart As Long, nTab As Long, nHead As Long, nOther As Long, p As Object
    For Each v In TagNames(d)
        If Left$(v, 5) = "_SKP_" Then
            nPart = nPart + 1
        ElseIf Left$(v, 4) = "_SKA" Then
            nTab = nTab + 1
        ElseIf Left$(v, 4) = "_SKH" Then
            nHead = nHead + 1
        Else
            nOther = nOther + 1
        End If
    Next
    TagRow c, nPart, "which Quick Part a table, header, footer or cover came from"
    TagRow c, nTab, "that a table's row roles are set"
    TagRow c, nHead, "which section of our outline a heading is"
    TagRow c, nOther, "something Stationkeeper keeps track of"
    For Each p In d.CustomDocumentProperties
        If OurProperty(p.Name) Then c.Add SKW_Row("Stationkeeper tag", "File property " & p.Name, "File > Info", "", CStr(p.Value))
    Next
    Set SKW_TagRows = c
End Function

Private Sub TagRow(ByVal c As Collection, ByVal n As Long, ByVal what As String)
    If n = 0 Then Exit Sub
    c.Add SKW_Row("Stationkeeper tag", n & " hidden tag" & IIf(n = 1, " that says ", "s that say ") & what, "Hidden", "", "Metadata Clean Copy takes them out of the copy you send")
End Sub

' Takes them out of d. Returns how many bookmarks went.
Public Function SKW_TagsOut(ByVal d As Object) As Long
    Dim v As Variant, sh As Boolean, i As Long, names As Collection
    Set names = TagNames(d)
    On Error Resume Next                       ' one that will not go is still listed by SKW_TagRows
    sh = d.Bookmarks.ShowHidden
    d.Bookmarks.ShowHidden = True
    For Each v In names
        d.Bookmarks(CStr(v)).Delete
        If Not d.Bookmarks.Exists(CStr(v)) Then SKW_TagsOut = SKW_TagsOut + 1
    Next
    d.Bookmarks.ShowHidden = sh
    For i = d.CustomDocumentProperties.Count To 1 Step -1
        If OurProperty(d.CustomDocumentProperties(i).Name) Then d.CustomDocumentProperties(i).Delete
    Next
End Function

Public Function SKW_PDFWithBookmarks(ByVal target As String) As String
    Dim d As Object, msg As String, leftOver As New Collection
    If Documents.Count = 0 Then SKW_PDFWithBookmarks = "Open a document first.": Exit Function
    Set d = ActiveDocument
    If Len(target) = 0 Then target = SKW_DefaultOut(".pdf")
    If Len(target) = 0 Then SKW_PDFWithBookmarks = "Save the document first, so the PDF has a folder to go in.": Exit Function
    msg = SKW_NumbersNow(leftOver)            ' 1.66.0 (QP-5): the PDF never carries an old number
    On Error GoTo Fail
    SKW_Status "Saving the PDF..."
    d.ExportAsFixedFormat OutputFileName:=target, ExportFormat:=wdExportFormatPDF, OpenAfterExport:=False, _
        OptimizeFor:=wdExportOptimizeForPrint, Range:=wdExportAllDocument, Item:=wdExportDocumentContent, _
        IncludeDocProps:=False, KeepIRM:=True, CreateBookmarks:=wdExportCreateHeadingBookmarks, _
        DocStructureTags:=True, BitmapMissingFonts:=True, UseISO19005_1:=False
    SKW_Status ""
    SKW_PDFWithBookmarks = "Saved the PDF: " & target & vbCr & "Bookmarks come from the headings; tagged for screen readers; file details left out." & vbCr & _
        "Numbers first: " & msg & IIf(leftOver.Count > 0, vbCr & "Run Update Field Codes to see the list.", "")
    Exit Function
Fail:
    SKW_PDFWithBookmarks = "The PDF could not be saved: " & Err.Description
End Function
