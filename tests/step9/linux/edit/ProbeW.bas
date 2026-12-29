Attribute VB_Name = "ProbeW"
Option Explicit
Public Declare Function SendMessageW Lib "user32" (ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
Public Declare Function GetWindowLongPtrW Lib "user32" (ByVal hWnd As LongPtr, ByVal n As Long) As LongPtr
Public Declare Function SetWindowLongPtrW Lib "user32" (ByVal hWnd As LongPtr, ByVal n As Long, ByVal v As LongPtr) As LongPtr
Public Declare Function GetClientRect Lib "user32" (ByVal hWnd As LongPtr, ByVal r As LongPtr) As Long
Public Declare Function GetWindowRect Lib "user32" (ByVal hWnd As LongPtr, ByVal r As LongPtr) As Long
Public Declare Function CreateFontW Lib "gdi32" (ByVal cHeight As Long, ByVal cWidth As Long, ByVal cEscapement As Long, ByVal cOrientation As Long, _
    ByVal cWeight As Long, ByVal bItalic As Long, ByVal bUnderline As Long, ByVal bStrikeOut As Long, ByVal iCharSet As Long, _
    ByVal iOutPrecision As Long, ByVal iClipPrecision As Long, ByVal iQuality As Long, ByVal iPitchAndFamily As Long, _
    ByVal pszFaceName As LongPtr) As LongPtr
Public Declare Function GetDC Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
Public Declare Function ReleaseDC Lib "user32" (ByVal hWnd As LongPtr, ByVal hDC As LongPtr) As Long
Public Declare Function SelectObject Lib "gdi32" (ByVal hDC As LongPtr, ByVal h As LongPtr) As LongPtr
Public Declare Function GetTextExtentPoint32W Lib "gdi32" (ByVal hDC As LongPtr, ByVal s As LongPtr, ByVal c As Long, ByVal p As LongPtr) As Long
Public Declare Function GetTextMetricsW Lib "gdi32" (ByVal hDC As LongPtr, ByVal p As LongPtr) As Long
Public Declare Function GetScrollInfo Lib "user32" (ByVal hWnd As LongPtr, ByVal nBar As Long, ByVal lpsi As LongPtr) As Long
Public Declare Function SetFocus Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
Public Declare Function SetWindowPos Lib "user32" (ByVal hWnd As LongPtr, ByVal a As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal f As Long) As Long
Public Declare Function EnableWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal b As Long) As Long
Public Declare Function GetTickCount64 Lib "kernel32" () As LongLong
Public Declare Function GetGUIThreadInfo Lib "user32" (ByVal t As Long, ByVal p As LongPtr) As Long
Public Declare Function GetCaretPos Lib "user32" (ByVal p As LongPtr) As Long

Public Function Rc(ByVal h As LongLong) As String
    Dim r(0 To 3) As Long
    ProbeW.SendMessageW h, &HB2, 0, VarPtr(r(0))
    Rc = "fmt " & r(0) & "," & r(1) & "," & r(2) & "," & r(3)
    ProbeW.GetClientRect h, VarPtr(r(0))
    Rc = Rc & " client " & r(2) & "x" & r(3)
    Rc = Rc & " margins " & Hex$(ProbeW.SendMessageW(h, &HD4, 0, 0)) & " style " & Hex$(ProbeW.GetWindowLongPtrW(h, -16)) & " ex " & Hex$(ProbeW.GetWindowLongPtrW(h, -20))
End Function

Public Function Bar(ByVal h As LongLong, ByVal n As Long) As String
    Dim s(0 To 6) As Long
    s(0) = 28: s(1) = 23
    If ProbeW.GetScrollInfo(h, n, VarPtr(s(0))) = 0 Then Bar = "none": Exit Function
    Bar = s(2) & ".." & s(3) & " page " & s(4) & " at " & s(5)
End Function

Public Function Caret() As String
    Dim p(0 To 1) As Long, g(0 To 17) As Long
    g(0) = 72
    ProbeW.GetGUIThreadInfo Win32.GetCurrentThreadId(), VarPtr(g(0))
    ProbeW.GetCaretPos VarPtr(p(0))
    Caret = p(0) & "," & p(1) & " (" & g(14) & "," & g(15) & "," & g(16) & "," & g(17) & ") flags " & g(1) & " h" & IIf(g(12) <> 0, 1, 0)
End Function
