' =====================================================================
' The Stationkeeper look (1.6.0). This form is never shown: it holds the
' satellite pictures (imgLogo, imgIcon, put in when the kit is built, so no
' file is needed on the PC) and dresses the other forms:
'   Dress frm, title, subtitle, primaryButtons
'     a navy band with the satellite and the name, an amber line under it,
'     a light page, navy main buttons; the icon in the title bar.
'   SetIcon frm      the satellite in the title bar (call from Activate too)
'   OnTop frm        keeps the form above every other window, so one beside PowerPoint is not lost behind it (1.72.0; from Activate)
'   Beside frm, cls  puts the form clear of another program's window where the screen has room, else in the corner (1.74.0; from Activate)
'   FitBeside frm, cls, least  how wide the form can be and stay clear of that window, in points (1.75.0; before Beside)
'   Sizable frm      a border the user can drag (call from Activate); Fit frm widens the band after a resize
' The kit's copy is frmSKBrand; the tools carry their own copy, frmSKWBrand,
' so either can be installed or removed alone.
' =====================================================================
Option Explicit

Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type
Private Type MONITORINFO
    cbSize As Long
    rcMonitor As RECT
    rcWork As RECT
    dwFlags As Long
End Type

#If VBA7 Then
Private Declare PtrSafe Function FindWindowA Lib "user32" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
Private Declare PtrSafe Function SendMessageA Lib "user32" (ByVal hWnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal hWnd As LongPtr, ByRef r As RECT) As Long
Private Declare PtrSafe Function IsIconic Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function MonitorFromWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal dwFlags As Long) As LongPtr
Private Declare PtrSafe Function GetMonitorInfoA Lib "user32" (ByVal hMonitor As LongPtr, ByRef mi As MONITORINFO) As Long
Private Declare PtrSafe Function DrawMenuBar Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function SetWindowPos Lib "user32" (ByVal hWnd As LongPtr, ByVal hWndInsertAfter As LongPtr, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
#If Win64 Then
Private Declare PtrSafe Function GetWindowLongPtrA Lib "user32" (ByVal hWnd As LongPtr, ByVal nIndex As Long) As LongPtr
Private Declare PtrSafe Function SetWindowLongPtrA Lib "user32" (ByVal hWnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
#Else
Private Declare PtrSafe Function GetWindowLongPtrA Lib "user32" Alias "GetWindowLongA" (ByVal hWnd As LongPtr, ByVal nIndex As Long) As LongPtr
Private Declare PtrSafe Function SetWindowLongPtrA Lib "user32" Alias "SetWindowLongA" (ByVal hWnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
#End If
#Else
Private Declare Function FindWindowA Lib "user32" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
Private Declare Function SendMessageA Lib "user32" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function GetWindowRect Lib "user32" (ByVal hWnd As Long, ByRef r As RECT) As Long
Private Declare Function IsIconic Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function MonitorFromWindow Lib "user32" (ByVal hWnd As Long, ByVal dwFlags As Long) As Long
Private Declare Function GetMonitorInfoA Lib "user32" (ByVal hMonitor As Long, ByRef mi As MONITORINFO) As Long
Private Declare Function DrawMenuBar Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function SetWindowPos Lib "user32" (ByVal hWnd As Long, ByVal hWndInsertAfter As Long, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
Private Declare Function GetWindowLongPtrA Lib "user32" Alias "GetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long) As Long
Private Declare Function SetWindowLongPtrA Lib "user32" Alias "SetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
#End If

Private Const GWL_STYLE As Long = -16
Private Const WS_THICKFRAME As Long = &H40000

Private Const WM_SETICON As Long = &H80
Private Const BAND_H As Single = 50
' Stationkeeper colors (Windows writes them blue-green-red): navy #163460, amber #FFB81C,
' page #F5F8FC, subtitle #C9D4E3, ink #142030.
Private Const C_NAVY As Long = &H603416
Private Const C_AMBER As Long = &H1CB8FF
Private Const C_PAGE As Long = &HFCF8F5
Private Const C_SUBTLE As Long = &HE3D4C9
Private Const C_INK As Long = &H302014

Public Property Get Navy() As Long
    Navy = C_NAVY
End Property

Public Property Get Amber() As Long
    Amber = C_AMBER
End Property

Public Property Get PageColor() As Long
    PageColor = C_PAGE
End Property

' Dresses a form once all its controls are made. primary: names of the main buttons, "btnRun|btnSave".
Public Sub Dress(ByVal frm As Object, ByVal title As String, ByVal subtitle As String, Optional ByVal primary As String = "")
    Dim c As Object, oldBack As Long, band As Object, im As Object, lb As Object, w As Single
    On Error Resume Next
    If Not frm.Controls("lblSKBand") Is Nothing Then
        If Err.Number = 0 Then Exit Sub
    End If
    Err.Clear
    oldBack = frm.BackColor
    ' Room for the band: everything on the form itself moves down.
    For Each c In frm.Controls
        If c.Parent.Name = frm.Name Then c.Top = c.Top + BAND_H
    Next
    frm.Height = frm.Height + BAND_H
    w = frm.InsideWidth
    frm.BackColor = C_PAGE
    Set band = frm.Controls.Add("Forms.Label.1", "lblSKBand")
    band.Left = 0: band.Top = 0: band.Width = w: band.Height = BAND_H - 3
    band.BackStyle = 1: band.BackColor = C_NAVY: band.Caption = ""
    Set im = frm.Controls.Add("Forms.Image.1", "imgSKLogo")
    im.Left = 8: im.Top = 5: im.Width = 37.5: im.Height = 37.5
    im.BorderStyle = 0: im.BackStyle = 0: im.PictureSizeMode = 1
    Set im.Picture = Me.Controls("imgLogo").Picture
    Set lb = frm.Controls.Add("Forms.Label.1", "lblSKTitle")
    lb.Left = 54: lb.Top = 6: lb.Width = w - 64: lb.Height = 20
    lb.BackStyle = 0: lb.ForeColor = &HFFFFFF: lb.Caption = title
    lb.Font.Name = "Segoe UI": lb.Font.Size = 13: lb.Font.Bold = True
    Set lb = frm.Controls.Add("Forms.Label.1", "lblSKSubtitle")
    lb.Left = 54: lb.Top = 27: lb.Width = w - 64: lb.Height = 14
    lb.BackStyle = 0: lb.ForeColor = C_SUBTLE: lb.Caption = subtitle
    lb.Font.Name = "Segoe UI": lb.Font.Size = 8.5
    Set lb = frm.Controls.Add("Forms.Label.1", "lblSKLine")
    lb.Left = 0: lb.Top = BAND_H - 3: lb.Width = w: lb.Height = 3
    lb.BackStyle = 1: lb.BackColor = C_AMBER: lb.Caption = ""
    ' The rest of the form: the page color, navy main buttons.
    For Each c In frm.Controls
        If Left$(c.Name, 5) <> "lblSK" And c.Name <> "imgSKLogo" Then
            Select Case TypeName(c)
                Case "Label", "CheckBox", "OptionButton"
                    If c.BackStyle = 1 And (c.BackColor = oldBack Or c.BackColor = &HFFFFFF Or c.BackColor = &H8000000F) Then c.BackStyle = 0
                    If c.ForeColor = &H80000012 Or c.ForeColor = 0 Then c.ForeColor = C_INK
                Case "CommandButton"
                    If InStr(1, "|" & primary & "|", "|" & c.Name & "|", vbTextCompare) > 0 Then
                        c.BackColor = C_NAVY: c.ForeColor = &HFFFFFF: c.Font.Bold = True
                    Else
                        c.BackColor = &HFFFFFF: c.ForeColor = C_INK
                    End If
                Case "MultiPage"
                    c.BackColor = C_PAGE
                Case "Frame"
                    If c.BackColor = oldBack Or c.BackColor = &H8000000F Or c.BackColor = &HFFFFFF Then c.BackColor = C_PAGE
            End Select
        End If
    Next
    SetIcon frm
End Sub

' The satellite in the form's title bar. The window has to exist: call it from Activate as well.
Public Sub SetIcon(ByVal frm As Object)
    Dim h As LongPtr, hIcon As LongPtr
    On Error Resume Next
    hIcon = Me.Controls("imgIcon").Picture.Handle
    If hIcon = 0 Then Exit Sub
    h = FindWindowA("ThunderDFrame", frm.Caption)
    If h = 0 Then h = FindWindowA("ThunderXFrame", frm.Caption)
    If h = 0 Then Exit Sub
    SendMessageA h, WM_SETICON, 0, hIcon
    SendMessageA h, WM_SETICON, 1, hIcon
End Sub

#If VBA7 Then
Private Function WindowOf(ByVal frm As Object) As LongPtr
#Else
Private Function WindowOf(ByVal frm As Object) As Long
#End If
    On Error Resume Next
    WindowOf = FindWindowA("ThunderDFrame", frm.Caption)
    If WindowOf = 0 Then WindowOf = FindWindowA("ThunderXFrame", frm.Caption)
End Function

' Keeps the form above other programs' windows, where it is, without taking the keyboard.
Public Sub OnTop(ByVal frm As Object)
    On Error Resume Next
    SetWindowPos WindowOf(frm), -1, 0, 0, 0, 0, 19            ' HWND_TOPMOST; no move, no size, not made active
End Sub

' Puts the form beside the front window of another program (cls: its window class), clear of it where that screen has room, else in the
' screen's lower right corner. 1.74.0 (D89): the deck's window opened over the slide. Nothing is moved when that window is not there.
Public Sub Beside(ByVal frm As Object, ByVal cls As String)
#If VBA7 Then
    Dim h As LongPtr, o As LongPtr
#Else
    Dim h As Long, o As Long
#End If
    Dim f As RECT, w As RECT, mi As MONITORINFO, xy As Variant
    On Error Resume Next
    h = WindowOf(frm)
    o = FindWindowA(cls, vbNullString)
    If h = 0 Or o = 0 Then Exit Sub
    If IsIconic(o) <> 0 Then Exit Sub
    If GetWindowRect(h, f) = 0 Or GetWindowRect(o, w) = 0 Then Exit Sub
    mi.cbSize = LenB(mi)
    If GetMonitorInfoA(MonitorFromWindow(o, 2), mi) = 0 Then Exit Sub
    xy = Split(BesideAt(w.Left, w.Top, w.Right, w.Bottom, mi.rcWork.Left, mi.rcWork.Top, mi.rcWork.Right, mi.rcWork.Bottom, f.Right - f.Left, f.Bottom - f.Top), ",")
    SetWindowPos h, 0, CLng(xy(0)), CLng(xy(1)), 0, 0, 21      ' no size, no order, not made active
End Sub

' How wide the form can open and stay clear of that window, in points: its own width where the screen has room for it, else the wider of the
' two sides when that is at least least, else its own. 1.75.0 (D89).
Public Function FitBeside(ByVal frm As Object, ByVal cls As String, ByVal least As Single) As Single
#If VBA7 Then
    Dim h As LongPtr, o As LongPtr
#Else
    Dim h As Long, o As Long
#End If
    Dim f As RECT, w As RECT, mi As MONITORINFO, px As Double, n As Long
    FitBeside = frm.Width
    On Error Resume Next
    h = WindowOf(frm)
    o = FindWindowA(cls, vbNullString)
    If h = 0 Or o = 0 Then Exit Function
    If IsIconic(o) <> 0 Then Exit Function
    If GetWindowRect(h, f) = 0 Or GetWindowRect(o, w) = 0 Then Exit Function
    mi.cbSize = LenB(mi)
    If GetMonitorInfoA(MonitorFromWindow(o, 2), mi) = 0 Then Exit Function
    If f.Right <= f.Left Or frm.Width <= 0 Then Exit Function
    px = (f.Right - f.Left) / frm.Width                       ' pixels to a point, on this screen
    n = FitAt(w.Left, w.Top, w.Right, w.Bottom, mi.rcWork.Left, mi.rcWork.Top, mi.rcWork.Right, mi.rcWork.Bottom, f.Right - f.Left, f.Bottom - f.Top, CLng(least * px))
    If n < f.Right - f.Left Then FitBeside = Int(n / px)      ' rounded down, so it does not reach over by a pixel
End Function

' The width for a form fw by fh beside a window (wl, wt, wr, wb) on a screen (sl, st, sr, sb), never under least unless it stays as it is.
Public Function FitAt(ByVal wl As Long, ByVal wt As Long, ByVal wr As Long, ByVal wb As Long, ByVal sl As Long, ByVal st As Long, ByVal sr As Long, ByVal sb As Long, _
        ByVal fw As Long, ByVal fh As Long, ByVal least As Long) As Long
    Dim room As Long
    FitAt = fw
    room = sr - wr
    If wl - sl > room Then room = wl - sl
    If room >= fw Or sb - wb >= fh Or wt - st >= fh Then Exit Function
    If room >= least Then FitAt = room
End Function

' "x,y": where a form fw by fh goes beside a window (wl, wt, wr, wb) on a screen (sl, st, sr, sb): right, left, below, above, else the corner.
Public Function BesideAt(ByVal wl As Long, ByVal wt As Long, ByVal wr As Long, ByVal wb As Long, ByVal sl As Long, ByVal st As Long, ByVal sr As Long, ByVal sb As Long, _
        ByVal fw As Long, ByVal fh As Long) As String
    Dim x As Long, y As Long
    x = wr - fw: y = wt
    If sr - wr >= fw Then
        x = wr
    ElseIf wl - sl >= fw Then
        x = wl - fw
    ElseIf sb - wb >= fh Then
        y = wb
    ElseIf wt - st >= fh Then
        y = wt - fh
    Else
        x = sr - fw: y = sb - fh
    End If
    If x > sr - fw Then x = sr - fw
    If x < sl Then x = sl
    If y > sb - fh Then y = sb - fh
    If y < st Then y = st
    BesideAt = x & "," & y
End Function

' Gives the form a border the user can drag to resize it. The window has to exist: call it from Activate.
' The form lays its own controls out again in its Resize event.
Public Sub Sizable(ByVal frm As Object)
#If VBA7 Then
    Dim h As LongPtr, st As LongPtr
#Else
    Dim h As Long, st As Long
#End If
    On Error Resume Next
    h = WindowOf(frm)
    If h = 0 Then Exit Sub
    st = GetWindowLongPtrA(h, GWL_STYLE)
    If (st And WS_THICKFRAME) = WS_THICKFRAME Then Exit Sub
    SetWindowLongPtrA h, GWL_STYLE, st Or WS_THICKFRAME
    DrawMenuBar h
End Sub

Public Function IsSizable(ByVal frm As Object) As Boolean
#If VBA7 Then
    Dim h As LongPtr
#Else
    Dim h As Long
#End If
    On Error Resume Next
    h = WindowOf(frm)
    If h = 0 Then Exit Function
    IsSizable = ((GetWindowLongPtrA(h, GWL_STYLE) And WS_THICKFRAME) = WS_THICKFRAME)
End Function

' The band follows the form's width after a resize.
Public Sub Fit(ByVal frm As Object)
    Dim w As Single
    On Error Resume Next
    w = frm.InsideWidth
    frm.Controls("lblSKBand").Width = w
    frm.Controls("lblSKLine").Width = w
    frm.Controls("lblSKTitle").Width = w - 64
    frm.Controls("lblSKSubtitle").Width = w - 64
End Sub

' For the tests: what the dressing put on a form.
Public Function Probe(ByVal frm As Object) As String
    Dim s As String
    On Error Resume Next
    s = "band=" & Hex$(frm.Controls("lblSKBand").BackColor)
    s = s & " line=" & Hex$(frm.Controls("lblSKLine").BackColor)
    s = s & " title=" & frm.Controls("lblSKTitle").Caption
    s = s & " logo=" & (frm.Controls("imgSKLogo").Picture.Handle <> 0)
    s = s & " icon=" & Me.Controls("imgIcon").Picture.Type
    s = s & " page=" & Hex$(frm.BackColor)
    Probe = s
End Function
