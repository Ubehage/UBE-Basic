Attribute VB_Name = "Styles"
' The look of today's Windows (every project without VisualStyles=0 or a manifest of its own that does not ask for common controls 6) for what the library
' draws itself. Without it nothing of this is in the program.
Option Explicit

Private Declare Function OpenThemeData Lib "uxtheme" (ByVal hWnd As LongPtr, ByVal pszClassList As LongPtr) As LongPtr
Private Declare Function CloseThemeData Lib "uxtheme" (ByVal hTheme As LongPtr) As Long
Private Declare Function DrawThemeBackground Lib "uxtheme" (ByVal hTheme As LongPtr, ByVal hDC As LongPtr, ByVal iPartId As Long, ByVal iStateId As Long, _
    ByVal pRect As LongPtr, ByVal pClipRect As LongPtr) As Long
Private Declare Function GetThemePartSize Lib "uxtheme" (ByVal hTheme As LongPtr, ByVal hDC As LongPtr, ByVal iPartId As Long, ByVal iStateId As Long, _
    ByVal prc As LongPtr, ByVal eSize As Long, ByVal psz As LongPtr) As Long
Private Declare Function GetModuleHandleW Lib "kernel32" (ByVal lpModuleName As LongPtr) As LongPtr
Private Declare Function ExcludeClipRect Lib "gdi32" (ByVal hdc As LongPtr, ByVal left As Long, ByVal top As Long, ByVal right As Long, ByVal bottom As Long) As Long
Private Declare Function GetWindowDC Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
Private Declare Function DwmSetWindowAttribute Lib "dwmapi" (ByVal hWnd As LongPtr, ByVal Which As Long, ByRef Value As Long, ByVal Size As Long) As Long
Private Declare Function SetWindowTheme Lib "uxtheme" (ByVal hWnd As LongPtr, ByVal App As LongPtr, ByVal Ids As LongPtr) As Long
Private Declare Sub RtlGetNtVersionNumbers Lib "ntdll" (ByRef Major As Long, ByRef Minor As Long, ByRef Build As Long)

Private mKnown As Long            ' 1: the process has common controls 6, 2: it has not (a component in another's program)

' The window hWnd has today's look: not when SetWindowTheme took it away, or the user has turned the themes off.
Public Function StylesOn(ByVal hWnd As LongLong) As Boolean
    Dim t As LongLong
    If ProjectStyled = 0 Then Exit Function
    If mKnown = 0 Then
        Win32.InitCommonControls
        mKnown = IIf(SysProcAddress(GetModuleHandleW(StrPtr("comctl32.dll")), "TaskDialogIndirect", 0) <> 0, 1, 2)
    End If
    If mKnown <> 1 Then Exit Function
    t = OpenThemeData(hWnd, StrPtr("Button"))
    If t = 0 Then Exit Function
    CloseThemeData t
    StylesOn = True
End Function

' The color between two: Part of 256 is the second one's.
Public Function Between(ByVal A As Long, ByVal B As Long, ByVal Part As Long) As Long
    Dim i As Long, k As Long
    k = 1
    For i = 1 To 3
        Between = Between + ((((A \ k) And 255) * (256 - Part) + ((B \ k) And 255) * Part) \ 256) * k
        k = k * 256
    Next
End Function

' A ground on which the lines of the light theme are too bright.
Public Function IsDark(ByVal Color As Long) As Boolean
    IsDark = (Color And 255) * 3 + (Color \ 256 And 255) * 6 + (Color \ 65536 And 255) < 1000
End Function

' The text of a disabled control on Ground.
Public Function DimText(ByVal Ink As Long, ByVal Ground As Long) As Long
    If ProjectStyled = 0 Then DimText = Win32.GetSysColor(17): Exit Function                                    ' COLOR_GRAYTEXT
    If IsDark(Ground) Then DimText = Between(Ink, Ground, 128) Else DimText = Win32.GetSysColor(17)
End Function

' The brush of a thin line on Ground: DeleteObject it.
Private Function LineBrush(ByVal Ground As Long) As LongLong
    If IsDark(Ground) Then LineBrush = Win32.CreateSolidBrush(Between(Ground, vbWhite, 60)) Else LineBrush = Win32.CreateSolidBrush(Win32.GetSysColor(16))      ' COLOR_BTNSHADOW
End Function

' Draws a part of a kind of control ("Button" ...) in the rectangle at Place.
Public Sub DrawStyled(ByVal hWnd As LongLong, ByVal Dc As LongLong, ByVal Kind As String, ByVal Part As Long, ByVal State As Long, ByVal Place As LongLong)
    Dim t As LongLong
    If ProjectStyled = 0 Then Exit Sub
    t = OpenThemeData(hWnd, StrPtr(Kind))
    If t = 0 Then Exit Sub
    DrawThemeBackground t, Dc, Part, State, Place, 0
    CloseThemeData t
End Sub

' The frame of a Frame, without what is behind its caption (the rectangle at Skip). State: 1, or 2 for a disabled one.
Public Sub StyledBox(ByVal hWnd As LongLong, ByVal Dc As LongLong, ByVal State As Long, ByVal Place As LongLong, ByVal Skip As LongLong, ByVal Ground As Long)
    Dim was As Long, brush As LongLong
    If ProjectStyled = 0 Then Exit Sub
    was = Win32.SaveDC(Dc)
    If MemLong(Skip + 8) > MemLong(Skip) Then ExcludeClipRect Dc, MemLong(Skip) - 2, 0, MemLong(Skip + 8) + 2, MemLong(Skip + 12)
    If IsDark(Ground) Then
        brush = LineBrush(Ground)
        Win32.FrameRect Dc, Place, brush
        Win32.DeleteObject brush
    Else
        DrawStyled hWnd, Dc, "Button", 4, State, Place
    End If
    Win32.RestoreDC Dc, was
End Sub

' How wide (and high) the box of a check box (3) or the circle of an option button (2) is.
Public Function StyledMark(ByVal hWnd As LongLong, ByVal Dc As LongLong, ByVal Part As Long) As Long
    Dim t As LongLong, size(0 To 1) As Long
    StyledMark = 13
    If ProjectStyled = 0 Then Exit Function
    t = OpenThemeData(hWnd, StrPtr("Button"))
    If t = 0 Then Exit Function
    If GetThemePartSize(t, Dc, Part, 1, 0, 1, VarPtr(size(0))) = 0 Then StyledMark = size(0)                    ' TS_TRUE
    CloseThemeData t
End Function

' The edge of a window with WS_EX_CLIENTEDGE: a thin line, and inside it one of the window's own color.
Public Sub StyledFrame(ByVal hWnd As LongLong, ByVal Ground As Long)
    Dim dc As LongLong, r(0 To 3) As Long
    If ProjectStyled = 0 Then Exit Sub
    dc = GetWindowDC(hWnd)
    Win32.GetWindowRect hWnd, VarPtr(r(0))
    r(2) = r(2) - r(0): r(3) = r(3) - r(1): r(0) = 0: r(1) = 0
    StyledLines dc, r, Ground, True
    Win32.ReleaseDC hWnd, dc
End Sub

' The same two lines in a drawing.
Public Sub StyledLines(ByVal Dc As LongLong, R() As Long, ByVal Ground As Long, ByVal Both As Boolean)
    Dim q(0 To 3) As Long, brush As LongLong
    If ProjectStyled = 0 Then Exit Sub
    brush = LineBrush(Ground)
    Win32.FrameRect Dc, VarPtr(R(0)), brush
    Win32.DeleteObject brush
    If Not Both Then Exit Sub
    q(0) = R(0) + 1: q(1) = R(1) + 1: q(2) = R(2) - 1: q(3) = R(3) - 1
    brush = Win32.CreateSolidBrush(Ground)
    Win32.FrameRect Dc, VarPtr(q(0)), brush
    Win32.DeleteObject brush
End Sub

' A function that uxtheme has only by its number, and not in every Windows: it cannot be imported.
Private Sub AskTheme(ByVal Number As Long, ByVal A As LongLong, ByVal B As LongLong)
    Dim p As LongLong, rc As Long
    p = SysProcAddress(GetModuleHandleW(StrPtr("uxtheme.dll")), "", Number)
    If p <> 0 Then rc = ComCall(p, -1, A, B)
End Sub

' A window of a dialog in the IDE's dark theme (PagesDark.bas). Kind: 0 the dialog, 1 a control, 2 a box for text. Windows from 17763 has it.
Public Sub DarkWindow(ByVal hWnd As LongLong, ByVal Kind As Long)
    Dim a As Long, b As Long, build As Long, s As String, yes As Long, n(0 To 7) As LongLong
    RtlGetNtVersionNumbers a, b, build
    If (build And &HFFFF&) < 17763 Or hWnd = 0 Then Exit Sub
    yes = 1
    AskTheme 133, hWnd, 1                   ' AllowDarkModeForWindow
    If Kind = 0 Then
        If DwmSetWindowAttribute(hWnd, 20, yes, 4) <> 0 Then DwmSetWindowAttribute hWnd, 19, yes, 4        ' DWMWA_USE_IMMERSIVE_DARK_MODE
        Exit Sub
    End If
    s = IIf(Kind = 2, "DarkMode_CFD", "DarkMode_Explorer")
    SetWindowTheme hWnd, StrPtr(s), 0
    MemLong(VarPtr(n(0))) = 64              ' COMBOBOXINFO: hwndList at 56
    s = "DarkMode_Explorer"
    If Win32.GetComboBoxInfo(hWnd, VarPtr(n(0))) <> 0 Then If n(7) <> 0 Then AskTheme 133, n(7), 1: SetWindowTheme n(7), StrPtr(s), 0
End Sub

' What the windows of DarkWindow need of the process.
Public Sub DarkProcess(ByVal Yes As Boolean)
    Dim a As Long, b As Long, build As Long
    RtlGetNtVersionNumbers a, b, build
    If (build And &HFFFF&) < 17763 Then Exit Sub
    AskTheme 135, IIf(Yes, 2, 0), 0         ' SetPreferredAppMode: ForceDark, Default
    AskTheme 136, 0, 0                      ' FlushMenuThemes
End Sub
