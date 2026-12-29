Attribute VB_Name = "SysKeys"
' The keyboard for SendKeys on Windows. Only std-lib sees these names; lin-lib has a module with the same procedures.
Option Explicit

Private Declare Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As LongPtr, ByVal lpdwProcessId As LongPtr) As Long
Private Declare Function LoadLibraryW Lib "kernel32" (ByVal lpLibFileName As LongPtr) As LongPtr
Private Declare Function GetExitCodeThread Lib "kernel32" (ByVal hThread As LongPtr, ByVal lpExitCode As LongPtr) As Long
Private Declare Function GetUserDefaultLCID Lib "kernel32" () As Long
Private Declare Function SendInput Lib "user32" (ByVal cInputs As Long, ByVal pInputs As LongPtr, ByVal cbSize As Long) As Long
Private Declare Function GetKeyboardLayout Lib "user32" (ByVal idThread As Long) As LongPtr
Private Declare Function VkKeyScanExW Lib "user32" (ByVal ch As Integer, ByVal dwhkl As LongPtr) As Integer
Private Declare Function MapVirtualKeyExW Lib "user32" (ByVal uCode As Long, ByVal uMapType As Long, ByVal dwhkl As LongPtr) As Long
Private Declare Function ToUnicodeEx Lib "user32" (ByVal wVirtKey As Long, ByVal wScanCode As Long, ByVal lpKeyState As LongPtr, _
    ByVal pwszBuff As LongPtr, ByVal cchBuff As Long, ByVal wFlags As Long, ByVal dwhkl As LongPtr) As Long

' The keyboard of the window that has the focus.
Public Function SysKeyLayout() As LongLong
    SysKeyLayout = GetKeyboardLayout(GetWindowThreadProcessId(GetForegroundWindow(), 0))
End Function

' The user's language, as Windows numbers them: 17 Japanese, 18 Korean.
Public Function SysKeyTongue() As Long
    SysKeyTongue = GetUserDefaultLCID() And 1023
End Function

' The key that gives a character and what is held with it (1 Shift, 2 Ctrl, 4 Alt); 0 for one without a key, or whose key waits for a
' second one (as ^ often does).
Public Function SysCharKey(ByVal Unit As Long, ByVal Layout As LongLong, ByRef Held As Long) As Long
    Dim r As Long
    r = VkKeyScanExW(UnitOf(Unit), Layout)
    If r = -1 Then Exit Function
    If IsDead(Layout, r) Then Exit Function
    Held = (r \ 256) And 7
    SysCharKey = r And 255
End Function

Private Function IsDead(ByVal Layout As LongLong, ByVal Scan As Long) As Boolean
    Dim state(0 To 255) As Byte, buf(0 To 7) As Integer, k As Long
    For k = 0 To 2
        If (Scan And 256 * 2 ^ k) <> 0 Then state(16 + k) = 128
    Next
    IsDead = (ToUnicodeEx(Scan And 255, MapVirtualKeyExW(Scan And 255, 0, Layout), VarPtr(state(0)), VarPtr(buf(0)), 8, 4, Layout) < 0)
End Function

' Sends all of it in one go, so that keys typed meanwhile do not come between. Caps Lock is off while text is typed; it, Num Lock and
' Scroll Lock are afterwards as they were.
Public Sub SysSendKeys(ByRef Q As KeyList)
    Dim b As LongLong, n As LongLong, i As LongLong, k As Long, isCaps As Boolean, turned(0 To 2) As Boolean, vk As Long, got As Long
    If Q.Count = 0 Then Exit Sub
    isCaps = IsCapsOn()
    turned(0) = isCaps
    For i = 0 To Q.Count - 1
        k = LockOf(Q.Keys(i))
        If k >= 0 Then turned(k) = Not turned(k)
    Next
    b = MemAlloc((Q.Count * 2 + 8) * 40)
    If isCaps Then PutKey b, n, 20, Q.Layout: PutKey b, n, 20 Or KEY_UP, Q.Layout
    For i = 0 To Q.Count - 1
        PutKey b, n, Q.Keys(i), Q.Layout
        If Q.Keys(i) >= KEY_CHAR Then PutKey b, n, Q.Keys(i) Or KEY_UP, Q.Layout
    Next
    For k = 0 To 2
        If turned(k) Then
            vk = Choose(k + 1, 20, 144, 145)
            PutKey b, n, vk, Q.Layout
            PutKey b, n, vk Or KEY_UP, Q.Layout
        End If
    Next
    got = SendInput(n, b, 40)
    MemFree b
    If got <> n Then RaiseNumber 17
End Sub

' Whether Caps Lock is on now. A thread knows only the keys it has been told of, so this one may be behind; a new thread starts with
' what is true. GetKeyState itself is what that thread runs, and its exit code the answer. (Joining the input of the thread that has
' the focus would make that one forget a Shift it has not read yet.)
Private Function IsCapsOn() As Boolean
    Dim h As LongLong, code As Long
    h = SysThreadCreate(SysProcAddress(LoadLibraryW(StrPtr("user32")), "GetKeyState", 0), 20)
    If h = 0 Then Exit Function
    SysThreadWait h
    If GetExitCodeThread(h, VarPtr(code)) = 0 Then code = 0
    SysThreadClose h
    IsCapsOn = (code And 1) <> 0
End Function

' 0 to 2 for Caps Lock, Num Lock, Scroll Lock going down, else -1.
Private Function LockOf(ByVal Key As Long) As Long
    Select Case Key
    Case 20: LockOf = 0
    Case 144: LockOf = 1
    Case 145: LockOf = 2
    Case Else: LockOf = -1
    End Select
End Function

' One INPUT: a key going down or up, or a character.
Private Sub PutKey(ByVal Buffer As LongLong, ByRef N As LongLong, ByVal Key As Long, ByVal Layout As LongLong)
    Dim p As LongLong, vk As Long, flags As Long
    p = Buffer + N * 40
    N = N + 1
    MemLong(p) = 1                                 ' INPUT_KEYBOARD: wVk at 8, wScan at 10, dwFlags at 12
    If (Key And KEY_UP) <> 0 Then flags = 2
    If (Key And KEY_CHAR) <> 0 Then
        MemInteger(p + 10) = UnitOf(Key And 65535)
        flags = flags Or 4
    Else
        vk = Key And 255
        MemInteger(p + 8) = vk
        MemInteger(p + 10) = MapVirtualKeyExW(vk, 0, Layout)
        Select Case vk
        Case 3, 33 To 40, 44, 45, 46, 144: flags = flags Or 1  ' the keys beside the number pad, not those on it
        End Select
    End If
    MemLong(p + 12) = flags
End Sub

Private Function UnitOf(ByVal Unit As Long) As Integer
    If Unit > 32767 Then UnitOf = Unit - 65536 Else UnitOf = Unit
End Function
