Attribute VB_Name = "Api"
Option Explicit
' Keys and mouse through the system, and the windows of the open menus: VB6, UBE on Windows (Win64) and UBE on Linux.
Public PopCount As Long, PopWide(0 To 9) As Long, PopHigh(0 To 9) As Long     ' the open popup windows, the newest first
Private mLeft(0 To 9) As Long, mTop(0 To 9) As Long
#If Linux Then
Private Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal Name As LongPtr) As LongPtr
Private Declare Function XDefaultRootWindow Lib "libX11.so.6" (ByVal Dpy As LongPtr) As LongPtr
Private Declare Function XFlush Lib "libX11.so.6" (ByVal Dpy As LongPtr) As Long
Private Declare Function XFree Lib "libX11.so.6" (ByVal P As LongPtr) As Long
Private Declare Function XSetErrorHandler Lib "libX11.so.6" (ByVal Handler As LongPtr) As LongPtr
Private Declare Function XKeysymToKeycode Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Sym As LongPtr) As Byte
Private Declare Function XQueryTree Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Win As LongPtr, Root As LongPtr, Parent As LongPtr, Kids As LongPtr, N As Long) As Long
Private Declare Function XGetWindowAttributes Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Win As LongPtr, A As Any) As Long
Private Declare Function XTestFakeMotionEvent Lib "libXtst.so.6" (ByVal Dpy As LongPtr, ByVal Scr As Long, ByVal X As Long, ByVal Y As Long, ByVal Wait As LongPtr) As Long
Private Declare Function XTestFakeButtonEvent Lib "libXtst.so.6" (ByVal Dpy As LongPtr, ByVal Btn As Long, ByVal Down As Long, ByVal Wait As LongPtr) As Long
Private Declare Function XTestFakeKeyEvent Lib "libXtst.so.6" (ByVal Dpy As LongPtr, ByVal Key As Long, ByVal Down As Long, ByVal Wait As LongPtr) As Long
Private Declare Sub CopyPtr Lib "libc.so.6" Alias "memcpy" (ToHere As LongPtr, ByVal From As LongPtr, ByVal N As LongPtr)
Private mDpy As LongPtr, mBefore As String

Private Function Display() As LongPtr
    If mDpy = 0 Then mDpy = XOpenDisplay(0)
    Display = mDpy
End Function

' The windows over all others that have come since LookBefore: the open menus.
Public Sub LookBefore()
    mBefore = ""
    mBefore = Overs(False)
End Sub

Public Sub LookAtPopups()
    Dim s As String
    PopCount = 0
    s = Overs(True)
End Sub

Private Function Overs(ByVal Take As Boolean) As String
    Dim r As LongPtr, p As LongPtr, k As LongPtr, w As LongPtr, n As Long, i As Long, a(0 To 39) As Long
    XQueryTree Display(), XDefaultRootWindow(Display()), r, p, k, n
    For i = n - 1 To 0 Step -1
        CopyPtr w, k + 8 * i, 8
        If XGetWindowAttributes(Display(), w, a(0)) <> 0 Then
            ' XWindowAttributes: x, y, width, height at 0 to 3, map_state at 23, override_redirect at 30
            If a(23) = 2 And a(30) <> 0 Then
                Overs = Overs & "|" & w & "|"
                If Take And InStr(mBefore, "|" & w & "|") = 0 And PopCount < 10 Then
                    mLeft(PopCount) = a(0): mTop(PopCount) = a(1): PopWide(PopCount) = a(2): PopHigh(PopCount) = a(3)
                    PopCount = PopCount + 1
                End If
            End If
        End If
    Next
    If k <> 0 Then XFree k
End Function

Public Function Inside() As String
End Function

Public Function InFront() As Boolean
    InFront = True
End Function

Private Sub OneKey(ByVal Vk As Long, ByVal IsDown As Long)
    Dim s As LongPtr
    Select Case Vk
    Case 13: s = &HFF0D&
    Case 27: s = &HFF1B&
    Case 18: s = &HFFE9&
    Case 37: s = &HFF51&
    Case 38: s = &HFF52&
    Case 39: s = &HFF53&
    Case 40: s = &HFF54&
    Case Else: s = Vk + 32
    End Select
    XTestFakeKeyEvent Display(), XKeysymToKeycode(Display(), s), IsDown, 0
    XFlush Display()
End Sub

Public Sub MouseTo(ByVal X As Long, ByVal Y As Long)
    XTestFakeMotionEvent Display(), -1, X, Y, 0
    XFlush Display()
End Sub

Public Sub Press()
    XTestFakeButtonEvent Display(), 1, 1, 0
    XTestFakeButtonEvent Display(), 1, 0, 0
    XFlush Display()
End Sub
#Else
#If Win64 Then
Private Declare Function FindWindowEx Lib "user32" Alias "FindWindowExA" (ByVal P As LongPtr, ByVal After As LongPtr, ByVal C As String, ByVal T As LongPtr) As LongPtr
Private Declare Function IsWindowVisible Lib "user32" (ByVal W As LongPtr) As Long
Private Declare Function GetWindowRect Lib "user32" (ByVal W As LongPtr, R As Any) As Long
Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal W As LongPtr, P As Long) As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal W As LongPtr, ByVal M As Long, ByVal A As LongPtr, ByVal B As LongPtr) As LongPtr
Private Declare Function GetMenuItemCount Lib "user32" (ByVal H As LongPtr) As Long
Private Declare Function GetMenuState Lib "user32" (ByVal H As LongPtr, ByVal N As Long, ByVal F As Long) As Long
Private Declare Function GetMenuString Lib "user32" Alias "GetMenuStringA" (ByVal H As LongPtr, ByVal N As Long, ByVal S As String, ByVal M As Long, ByVal F As Long) As Long
Private Declare Sub keybd_event Lib "user32" (ByVal Vk As Byte, ByVal Scan As Byte, ByVal F As Long, ByVal E As LongPtr)
Private Declare Sub mouse_event Lib "user32" (ByVal F As Long, ByVal X As Long, ByVal Y As Long, ByVal D As Long, ByVal E As LongPtr)
#Else
Private Declare Function FindWindowEx Lib "user32" Alias "FindWindowExA" (ByVal P As Long, ByVal After As Long, ByVal C As String, ByVal T As Long) As Long
Private Declare Function IsWindowVisible Lib "user32" (ByVal W As Long) As Long
Private Declare Function GetWindowRect Lib "user32" (ByVal W As Long, R As Any) As Long
Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal W As Long, P As Long) As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal W As Long, ByVal M As Long, ByVal A As Long, ByVal B As Long) As Long
Private Declare Function GetMenuItemCount Lib "user32" (ByVal H As Long) As Long
Private Declare Function GetMenuState Lib "user32" (ByVal H As Long, ByVal N As Long, ByVal F As Long) As Long
Private Declare Function GetMenuString Lib "user32" Alias "GetMenuStringA" (ByVal H As Long, ByVal N As Long, ByVal S As String, ByVal M As Long, ByVal F As Long) As Long
Private Declare Sub keybd_event Lib "user32" (ByVal Vk As Byte, ByVal Scan As Byte, ByVal F As Long, ByVal E As Long)
Private Declare Sub mouse_event Lib "user32" (ByVal F As Long, ByVal X As Long, ByVal Y As Long, ByVal D As Long, ByVal E As Long)
#End If
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
#If Win64 Then
Private Declare Function GetForegroundWindow Lib "user32" () As LongPtr
#Else
Private Declare Function GetForegroundWindow Lib "user32" () As Long
#End If
Private Declare Function SetCursorPos Lib "user32" (ByVal X As Long, ByVal Y As Long) As Long
Private mInside As String

Public Sub LookBefore()
End Sub

Public Sub LookAtPopups()
    Dim r(0 To 3) As Long, p As Long, i As Long, n As Long, f As Long, t As String
#If Win64 Then
    Dim w As LongPtr, h As LongPtr
#Else
    Dim w As Long, h As Long
#End If
    PopCount = 0: mInside = ""
    Do
        w = FindWindowEx(0, w, "#32768", 0)
        If w = 0 Then Exit Do
        GetWindowThreadProcessId w, p
        If p = GetCurrentProcessId() And IsWindowVisible(w) <> 0 Then
            GetWindowRect w, r(0)
            mLeft(PopCount) = r(0): mTop(PopCount) = r(1): PopWide(PopCount) = r(2) - r(0): PopHigh(PopCount) = r(3) - r(1)
            PopCount = PopCount + 1
            h = SendMessage(w, &H1E1, 0, 0)                            ' MN_GETHMENU
            mInside = mInside & " {"
            For i = 0 To GetMenuItemCount(h) - 1
                t = String$(100, " ")
                n = GetMenuString(h, i, t, 100, 1024)
                f = GetMenuState(h, i, 1024)
                mInside = mInside & IIf(i > 0, ", ", "") & IIf((f And 128) <> 0, "*", "") & IIf((f And 8) <> 0, "v", "") & IIf((f And 3) <> 0, "~", "") & Left$(t, n)
            Next
            mInside = mInside & "}"
        End If
    Loop
End Sub

Public Function InFront() As Boolean
    Dim p As Long
    GetWindowThreadProcessId GetForegroundWindow(), p
    InFront = (p = GetCurrentProcessId())
End Function

' What Windows says is in the open menus: * lit, v checked, ~ gray.
Public Function Inside() As String
    Inside = mInside
End Function

Private Sub OneKey(ByVal Vk As Long, ByVal IsDown As Long)
    keybd_event Vk, 0, IIf(IsDown <> 0, 0, 2) + IIf(Vk >= 37 And Vk <= 40, 1, 0), 0
End Sub

Public Sub MouseTo(ByVal X As Long, ByVal Y As Long)
    SetCursorPos X, Y
    mouse_event 1, 1, 0, 0, 0
End Sub

Public Sub Press()
    mouse_event 2, 0, 0, 0, 0
    mouse_event 4, 0, 0, 0, 0
End Sub
#End If

Public Sub Key(ByVal Vk As Long, Optional ByVal Hold As Long = 0)
    If Hold <> 0 Then OneKey Hold, 1
    OneKey Vk, 1
    OneKey Vk, 0
    If Hold <> 0 Then OneKey Hold, 0
End Sub

' The mouse to row N of Rows equal ones in the newest open menu.
Public Sub MouseToRow(ByVal N As Long, ByVal Rows As Long)
    LookAtPopups
    If PopCount = 0 Then Exit Sub
    MouseTo mLeft(0) + PopWide(0) \ 2, mTop(0) + 4 + (PopHigh(0) - 8) * (2 * N - 1) \ (2 * Rows)
End Sub
