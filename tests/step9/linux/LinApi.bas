Attribute VB_Name = "LinApi"
' Windows' functions that the tests call, for Linux: over std-lib's Win32 (without its Internal line) and libXtst. Only for tests.
Option Explicit
Private Declare Function XGetImage Lib "libX11.so.6" (ByVal D As LongPtr, ByVal W As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal Wide As Long, ByVal High As Long, ByVal Planes As LongPtr, ByVal Form As Long) As LongPtr

Private Declare Function poll Lib "libc.so.6" (ByVal Fds As LongPtr, ByVal Count As LongPtr, ByVal Timeout As Long) As Long
Private Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal n As LongPtr) As LongPtr
Private Declare Function XSync Lib "libX11.so.6" (ByVal d As LongPtr, ByVal n As Long) As Long
Private Declare Function XKeysymToKeycode Lib "libX11.so.6" (ByVal d As LongPtr, ByVal k As LongPtr) As Byte
Private Declare Function XTestFakeMotionEvent Lib "libXtst.so.6" (ByVal d As LongPtr, ByVal s As Long, ByVal x As Long, ByVal y As Long, ByVal t As LongPtr) As Long
Private Declare Function XTestFakeButtonEvent Lib "libXtst.so.6" (ByVal d As LongPtr, ByVal b As Long, ByVal p As Long, ByVal t As LongPtr) As Long
Private Declare Function XTestFakeKeyEvent Lib "libXtst.so.6" (ByVal d As LongPtr, ByVal b As Long, ByVal p As Long, ByVal t As LongPtr) As Long
Private Declare Function memcpy Lib "libc.so.6" (ByVal a As LongPtr, ByVal b As LongPtr, ByVal n As LongPtr) As LongPtr
Private mDpy As LongPtr

Private Function D() As LongPtr
    If mDpy = 0 Then mDpy = XOpenDisplay(0)
    D = mDpy
End Function

Public Sub LnSleep(ByVal ms As Long)
    poll 0, 0, ms
End Sub

Public Function LnSetCursorPos(ByVal X As Long, ByVal Y As Long) As Long
    XTestFakeMotionEvent D, -1, X, Y, 0: XSync D, 0
    LnSetCursorPos = 1
End Function

Public Sub Lnmouse_event(ByVal flags As Long, ByVal dx As Long, ByVal dy As Long, ByVal data As Long, ByVal extra As LongPtr)
    Dim b As Long, n As Long, i As Long
    Select Case flags And 127
    Case 2: b = 1: n = 1
    Case 4: b = 1: n = 0
    Case 8: b = 3: n = 1
    Case 16: b = 3: n = 0
    Case 32: b = 2: n = 1
    Case 64: b = 2: n = 0
    End Select
    If b <> 0 Then XTestFakeButtonEvent D, b, n, 0
    If (flags And 2048) <> 0 Then b = IIf(data > 0, 4, 5) Else If (flags And 4096) <> 0 Then b = IIf(data > 0, 7, 6)
    If (flags And 6144) <> 0 Then
        For i = 1 To Abs(data) \ 120
            XTestFakeButtonEvent D, b, 1, 0: XTestFakeButtonEvent D, b, 0, 0
        Next
    End If
    XSync D, 0
End Sub

Public Function LnMapVirtualKey(ByVal c As Long, ByVal t As Long) As Long
End Function

Public Sub Lnkeybd_event(ByVal vk As Byte, ByVal scan As Byte, ByVal flags As Long, ByVal extra As LongPtr)
    XTestFakeKeyEvent D, XKeysymToKeycode(D, SymOf(vk)), IIf((flags And 2) <> 0, 0, 1), 0
    XSync D, 0
End Sub

Private Function SymOf(ByVal vk As Long) As Long
    Select Case vk
    Case 65 To 90: SymOf = vk + 32
    Case 48 To 57, 32: SymOf = vk
    Case 96 To 105: SymOf = &HFFB0& + vk - 96
    Case 112 To 123: SymOf = &HFFBE& + vk - 112
    Case 8, 9, 13, 27: SymOf = &HFF00& + vk
    Case 16, 160: SymOf = &HFFE1&
    Case 161: SymOf = &HFFE2&
    Case 17, 162: SymOf = &HFFE3&
    Case 163: SymOf = &HFFE4&
    Case 18, 164: SymOf = &HFFE9&
    Case 165: SymOf = &HFFEA&
    Case 33: SymOf = &HFF55&
    Case 34: SymOf = &HFF56&
    Case 35: SymOf = &HFF57&
    Case 36: SymOf = &HFF50&
    Case 37: SymOf = &HFF51&
    Case 38: SymOf = &HFF52&
    Case 39: SymOf = &HFF53&
    Case 40: SymOf = &HFF54&
    Case 45: SymOf = &HFF63&
    Case 46: SymOf = &HFFFF&
    Case 93: SymOf = &HFF67&
    Case 20: SymOf = &HFFE5&
    Case 19: SymOf = &HFF13&
    Case 106: SymOf = &HFFAA&
    Case 107: SymOf = &HFFAB&
    Case 109: SymOf = &HFFAD&
    Case 111: SymOf = &HFFAF&
    Case 188: SymOf = 44
    Case 189: SymOf = 45
    Case 190: SymOf = 46
    End Select
End Function

' Win32 knows the windows of its own thread only, and so do these: none of the tests that are built with them has a second thread.

Public Function LnClientToScreen(ByVal h As LongPtr, ByVal p As LongPtr) As Long
    LnClientToScreen = Win32.ClientToScreen(h, p)
End Function
Public Function LnScreenToClient(ByVal h As LongPtr, ByVal p As LongPtr) As Long
    LnScreenToClient = Win32.ScreenToClient(h, p)
End Function
Public Function LnGetCursorPos(ByVal p As LongPtr) As Long
    LnGetCursorPos = Win32.GetCursorPos(p)
End Function
Public Function LnGetWindowRect(ByVal h As LongPtr, ByVal p As LongPtr) As Long
    LnGetWindowRect = Win32.GetWindowRect(h, p)
End Function
Public Function LnGetWindowLongPtr(ByVal h As LongPtr, ByVal n As Long) As LongPtr
    LnGetWindowLongPtr = Win32.GetWindowLongPtrW(h, n)
End Function
Public Function LnGetWindowLong(ByVal h As LongPtr, ByVal n As Long) As Long
    Dim v As LongLong
    v = Win32.GetWindowLongPtrW(h, n)
    memcpy VarPtr(LnGetWindowLong), VarPtr(v), 4
End Function
Public Function LnGetForegroundWindow() As LongPtr
    LnGetForegroundWindow = Win32.GetActiveWindow()
End Function
Public Function LnGetFocus() As LongPtr
    LnGetFocus = Win32.GetFocus()
End Function
Public Function LnGetWindow(ByVal h As LongPtr, ByVal n As Long) As LongPtr
    LnGetWindow = Win32.GetWindow(h, n)
End Function
Public Function LnGetWindowText(ByVal h As LongPtr, ByRef s As String, ByVal n As Long) As Long
    Dim t As String
    t = Space$(Win32.GetWindowTextLengthW(h) + 1)
    n = Win32.GetWindowTextW(h, StrPtr(t), Len(t))
    Mid$(s, 1) = Left$(t, n) & vbNullChar
    LnGetWindowText = n
End Function
Public Function LnIsWindowEnabled(ByVal h As LongPtr) As Long
    LnIsWindowEnabled = IIf((LnGetWindowLong(h, -16) And &H8000000) = 0, 1, 0)
End Function
Public Function LnSendMessage(ByVal h As LongPtr, ByVal m As Long, ByVal w As LongPtr, ByVal l As LongPtr) As LongPtr
    LnSendMessage = Win32.SendMessageW(h, m, w, l)
End Function
Public Function LnPostMessage(ByVal h As LongPtr, ByVal m As Long, ByVal w As LongPtr, ByVal l As LongPtr) As Long
    LnPostMessage = Win32.PostMessageW(h, m, w, l)
End Function
Public Function LnGetDC(ByVal h As LongPtr) As LongPtr
    If h = 0 Then LnGetDC = -5 Else LnGetDC = Win32.GetDC(h)
End Function
Public Function LnReleaseDC(ByVal h As LongPtr, ByVal dc As LongPtr) As Long
    If h <> 0 Then LnReleaseDC = Win32.ReleaseDC(h, dc)
End Function
Public Function LnBitBlt(ByVal hDestDC As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hSrcDC As LongPtr, _
    ByVal xSrc As Long, ByVal ySrc As Long, ByVal dwRop As Long) As Long
    If hSrcDC = -5 Then FromScreen hDestDC, X, Y, nWidth, nHeight, xSrc, ySrc: Exit Function
    LnBitBlt = Win32.BitBlt(hDestDC, X, Y, nWidth, nHeight, hSrcDC, xSrc, ySrc, dwRop)
End Function
Public Function LnGetPixel(ByVal hdc As LongPtr, ByVal X As Long, ByVal Y As Long) As Long
    LnGetPixel = Win32.GetPixel(hdc, X, Y)
End Function
Public Sub LnCopyMemory(ByVal a As LongPtr, ByVal b As LongPtr, ByVal n As LongPtr)
    memcpy a, b, n
End Sub
Public Function LnGetUserDefaultLCID() As Long
    LnGetUserDefaultLCID = 1033
End Function
Public Function LnGetMenu(ByVal h As LongPtr) As LongPtr
    LnGetMenu = MenuBars.GetMenu(h)
End Function
Public Function LnGetSubMenu(ByVal h As LongPtr, ByVal n As Long) As LongPtr
    LnGetSubMenu = MenuBars.GetSubMenu(h, n)
End Function
Public Function LnGetMenuItemCount(ByVal h As LongPtr) As Long
    LnGetMenuItemCount = MenuBars.GetMenuItemCount(h)
End Function
Public Function LnGetMenuState(ByVal h As LongPtr, ByVal n As Long, ByVal f As Long) As Long
    LnGetMenuState = MenuBars.GetMenuState(h, n, f)
End Function
Public Function LnGetMenuItemID(ByVal h As LongPtr, ByVal n As Long) As Long
    Dim m(0 To 9) As LongLong
    m(0) = 80 + 2 * 4294967296^
    If MenuBars.GetMenuItemInfoW(h, n, 1, VarPtr(m(0))) <> 0 Then LnGetMenuItemID = m(2) And 65535
End Function
Public Function LnGetMenuString(ByVal h As LongPtr, ByVal n As Long, ByRef s As String, ByVal c As Long, ByVal f As Long) As Long
    Dim m(0 To 9) As LongLong, t As String
    t = Space$(300)
    m(0) = 80 + 64 * 4294967296^: m(7) = StrPtr(t): m(8) = 300
    If MenuBars.GetMenuItemInfoW(h, n, 1, VarPtr(m(0))) = 0 Then Exit Function
    t = Left$(t, InStr(t & vbNullChar, vbNullChar) - 1)
    If Len(t) > c - 1 Then t = Left$(t, c - 1)
    Mid$(s, 1) = t & vbNullChar
    LnGetMenuString = Len(t)
End Function
Public Function LnGetClassName(ByVal h As LongPtr, ByRef s As String, ByVal n As Long) As Long
    Dim w As WinData
    Set w = WinOf(h)
    If w Is Nothing Then Exit Function
    Mid$(s, 1) = w.Kind.Name & vbNullChar
    LnGetClassName = Len(w.Kind.Name)
End Function
Public Function LnGetScrollInfo(ByVal h As LongPtr, ByVal n As Long, ByVal p As LongPtr) As Long
    LnGetScrollInfo = Win32.GetScrollInfo(h, n, p)
End Function
Private Sub FromScreen(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal SX As Long, ByVal SY As Long)
    Dim i As LongLong, b(0 To 9) As Long, bmp As LongLong, bits As LongLong, m As LongLong, old As LongLong, k As Long, full As Long, data As LongLong
    XServer.ShowDrawn
    XSync XServer.Dpy, 0
    poll 0, 0, 40
    If W > XScreens.ScreenWide() - SX Then W = XScreens.ScreenWide() - SX
    If H > XScreens.ScreenHigh() - SY Then H = XScreens.ScreenHigh() - SY
    i = XGetImage(XServer.Dpy, XServer.RootWnd, SX, SY, W, H, &HFFFFFF, 2)
    If i = 0 Then Exit Sub
    b(0) = 40: b(1) = W: b(2) = -H: b(3) = &H200001
    bmp = Win32.CreateDIBSection(0, VarPtr(b(0)), 0, VarPtr(bits), 0, 0)
    memcpy VarPtr(data), i + 16, 8: memcpy VarPtr(full), i + 44, 4
    For k = 0 To H - 1: memcpy bits + CLngLng(k) * W * 4, data + CLngLng(k) * full, W * 4: Next
    m = Win32.CreateCompatibleDC(0)
    old = Win32.SelectObject(m, bmp)
    Win32.BitBlt Dc, X, Y, W, H, m, 0, 0, &HCC0020
    Win32.SelectObject m, old
    Win32.DeleteDC m
    Win32.DeleteObject bmp
End Sub
