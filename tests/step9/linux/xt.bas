Attribute VB_Name = "xt"
Option Explicit
Option Console
' xt "m 100 200; d 1; u 1; k 38; w 200; K 50; L 50" : move, button down/up, key press+release, wait ms, key down, key up
Private Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal n As LongPtr) As LongPtr
Private Declare Function XSync Lib "libX11.so.6" (ByVal d As LongPtr, ByVal n As Long) As Long
Private Declare Function XTestFakeMotionEvent Lib "libXtst.so.6" (ByVal d As LongPtr, ByVal s As Long, ByVal x As Long, ByVal y As Long, ByVal t As LongPtr) As Long
Private Declare Function XTestFakeButtonEvent Lib "libXtst.so.6" (ByVal d As LongPtr, ByVal b As Long, ByVal p As Long, ByVal t As LongPtr) As Long
Private Declare Function XTestFakeKeyEvent Lib "libXtst.so.6" (ByVal d As LongPtr, ByVal b As Long, ByVal p As Long, ByVal t As LongPtr) As Long
Private Declare Function usleep Lib "libc.so.6" (ByVal n As Long) As Long
Sub Main()
    Dim d As LongPtr, p As Variant, a() As String, s As String
    d = XOpenDisplay(0)
    s = Replace(Command$, """", "")
    For Each p In Split(s, ";")
        a = Split(Trim$(p) & " 0 0", " ")
        Select Case a(0)
        Case "m": XTestFakeMotionEvent d, -1, CLng(a(1)), CLng(a(2)), 0
        Case "d": XTestFakeButtonEvent d, CLng(a(1)), 1, 0
        Case "u": XTestFakeButtonEvent d, CLng(a(1)), 0, 0
        Case "k": XTestFakeKeyEvent d, CLng(a(1)), 1, 0: XTestFakeKeyEvent d, CLng(a(1)), 0, 0
        Case "K": XTestFakeKeyEvent d, CLng(a(1)), 1, 0
        Case "L": XTestFakeKeyEvent d, CLng(a(1)), 0, 0
        Case "w": XSync d, 0: usleep CLng(a(1)) * 1000
        End Select
        XSync d, 0
        usleep 15000
    Next
End Sub
