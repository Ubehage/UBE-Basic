Attribute VB_Name = "GtkSys"
' GTK's work on Windows (GtkSysLin.bas has the same procedures for Linux): how its thread and those that call it wake each other, and what GTK has no
' call for. GDK takes the messages of its own thread's windows, and nobody else's.
Option Explicit

Private Declare Function RegisterClassExW Lib "user32" (ByVal wc As LongPtr) As Integer
Private Declare Function CreateWindowExW Lib "user32" (ByVal ex As Long, ByVal cls As LongPtr, ByVal title As LongPtr, ByVal style As Long, ByVal x As Long, ByVal y As Long, _
    ByVal w As Long, ByVal h As Long, ByVal parent As LongPtr, ByVal menu As LongPtr, ByVal inst As LongPtr, ByVal param As LongPtr) As LongPtr
Private Declare Function DefWindowProcW Lib "user32" (ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
Private Declare Function PostMessageW Lib "user32" (ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As Long
Private Declare Function SetWindowPos Lib "user32" (ByVal h As LongPtr, ByVal after As LongPtr, ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal hh As Long, ByVal flags As Long) As Long
Private Declare Function GetWindowRect Lib "user32" (ByVal h As LongPtr, ByVal place As LongPtr) As Long
Private Declare Function GetClientRect Lib "user32" (ByVal h As LongPtr, ByVal place As LongPtr) As Long
Private Declare Function EnableWindow Lib "user32" (ByVal h As LongPtr, ByVal isOn As Long) As Long
Private Declare Function GetWindowLongPtrW Lib "user32" (ByVal h As LongPtr, ByVal at As Long) As LongPtr
Private Declare Function SetWindowLongPtrW Lib "user32" (ByVal h As LongPtr, ByVal at As Long, ByVal v As LongPtr) As LongPtr
Private Declare Function CreateEventW Lib "kernel32" (ByVal security As LongPtr, ByVal manual As Long, ByVal isOn As Long, ByVal name As LongPtr) As LongPtr
Private Declare Function SetEvent Lib "kernel32" (ByVal h As LongPtr) As Long
Private Declare Function MsgWaitForMultipleObjects Lib "user32" (ByVal n As Long, ByVal handles As LongPtr, ByVal all As Long, ByVal ms As Long, ByVal mask As Long) As Long
Private Declare Function GetAsyncKeyState Lib "user32" (ByVal key As Long) As Integer
Private Declare Function gdk_win32_surface_get_handle Lib "~gtk*" (ByVal surface As LongPtr) As LongPtr
Private Declare Function g_setenv Lib "~glib" (ByVal name As LongPtr, ByVal value As LongPtr, ByVal overwrite As Long) As Long
Private Declare Function RevokeDragDrop Lib "ole32" (ByVal hWnd As LongPtr) As Long
Private Declare Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare Function SetForegroundWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function GetAncestor Lib "user32" (ByVal hWnd As LongPtr, ByVal Which As Long) As LongPtr
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare Function AttachThreadInput Lib "user32" (ByVal idAttach As Long, ByVal idAttachTo As Long, ByVal fAttach As Long) As Long
Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As LongPtr, ByVal P As LongPtr) As Long

Private Const WM_SERVE As Long = 32845
Private mRing As LongLong                ' a hidden window of GTK's thread: it gets WM_SERVE in every loop that Windows runs there, also while the user moves a window
Private mEvents() As LongLong            ' those that nobody waits for now
Private mEventCount As Long
Private mLock As LongLong

' ---------------------------------------------------------------- what is different here

Public Function GtkBackend() As String
    GtkBackend = "win32"
End Function

' The windows have Windows' own frame and title, as those of other programs; GTK would draw its own. (Who sets GTK_CSD=1 gets that.)
Public Sub BeforeStart()
    Dim k As Long
    k = g_setenv(U("GTK_CSD"), U("0"), 0)
End Sub

Public Sub ScreenOf(R() As Long)
    R(0) = 0: R(1) = 0: R(2) = Win32.GetSystemMetrics(0): R(3) = Win32.GetSystemMetrics(1)
End Sub

' What the frame of a window with this BorderStyle will take at the four sides.
Public Sub WindowFrameGuess(ByVal Border As Long, F() As Long)
    Dim r(0 To 3) As Long, s As Long, i As Long
    If Border <> 0 Then
        s = &HC80000: If Border = 2 Or Border = 5 Then s = &HCC0000
        Win32.AdjustWindowRectEx VarPtr(r(0)), s, 0, IIf(Border >= 4, 128, 256)
    End If
    F(0) = -r(0): F(1) = -r(1): F(2) = r(2): F(3) = r(3)
End Sub

' The KeyCode of a key by GDK's code of it.
Public Function OtherKey(ByVal Symbol As Long, ByVal Code As Long) As Integer
    OtherKey = Code And 255
End Function

Public Function WindowHandle(ByVal Window As LongLong) As LongLong
    WindowHandle = gtk_native_get_surface(Window)
    If WindowHandle <> 0 Then WindowHandle = gdk_win32_surface_get_handle(WindowHandle)
End Function

' The place of a window on the screen with its frame, in pixels: left, top, right, bottom.
Public Function WindowPlace(ByVal Handle As LongLong, R() As Long) As Boolean
    WindowPlace = GetWindowRect(Handle, VarPtr(R(0))) <> 0
End Function

' What its frame takes at the four sides.
Public Sub WindowFrame(ByVal Handle As LongLong, F() As Long)
    Dim a(0 To 3) As Long, c(0 To 3) As Long, x As Long
    If GetWindowRect(Handle, VarPtr(a(0))) = 0 Then Exit Sub
    GetClientRect Handle, VarPtr(c(0))
    x = (a(2) - a(0) - c(2)) \ 2
    F(0) = x: F(2) = x: F(3) = x: F(1) = a(3) - a(1) - c(3) - x
End Sub

' The icon of a window. (GDK could do it from textures, but never gives back the icons that it makes.) Mine: those that this one made, freed by DropIcons.
Public Sub PutIcons(ByVal Window As LongLong, ByVal Handle As LongLong, ByVal Icon As StdPicture, Mine() As LongLong)
    Dim old(0 To 1) As LongLong, i As Long, h As LongLong
    For i = 0 To 1
        old(i) = Mine(i)
        Mine(i) = Icon.IconOf(Win32.GetSystemMetrics(IIf(i = 0, 49, 11)))           ' SM_CXSMICON, SM_CXICON
        h = Mine(i)
        If h = 0 And Not Icon.IsEmpty Then h = Icon.Handle
        Win32.SendMessageW Handle, 128, i, h                                        ' WM_SETICON
    Next
    DropIcons old
End Sub

Public Sub DropIcons(Mine() As LongLong)
    Dim i As Long
    For i = 0 To 1
        If Mine(i) <> 0 Then Win32.DestroyIcon Mine(i): Mine(i) = 0
    Next
End Sub

Public Sub PutPlace(ByVal Handle As LongLong, ByVal X As Long, ByVal Y As Long)
    SetWindowPos Handle, 0, X, Y, 0, 0, 21                 ' SWP_NOSIZE, SWP_NOZORDER, SWP_NOACTIVATE
End Sub

' (A window that is shown is there.)
Public Sub WaitShown(ByVal Handle As LongLong)
End Sub

' The program shows a form of either set, or gives it the focus (Handle: that or a control on it). Windows makes it the active window of its thread, but leaves a window
' of another thread in front, and the two sets are of two threads.
Public Sub ComesFront(ByVal Handle As LongLong)
    Dim w As LongLong, t As Long, p As Long
    w = GetForegroundWindow()
    If w = 0 Then Exit Sub
    t = GetWindowThreadProcessId(w, VarPtr(p))
    If t = GetWindowThreadProcessId(Handle, 0) Or p <> GetCurrentProcessId() Then Exit Sub
    SetForegroundWindow GetAncestor(Handle, 2)                      ' GA_ROOT
End Sub

' The window that only the IDE's designer needs (GtkStage.cls): out of sight, without a button in the task bar, and it never becomes the active one.
Public Sub HideStage(ByVal Window As LongLong)
    Dim h As LongLong
    h = WindowHandle(Window)
    SetWindowLongPtrW h, -20, (GetWindowLongPtrW(h, -20) And Not &H40000^) Or &H8000080^     ' WS_EX_APPWINDOW; WS_EX_NOACTIVATE, WS_EX_TOOLWINDOW
    PutPlace h, -20000, -20000
End Sub

' The size of what is inside its frame. (GTK gives its widgets the size that a visible window is told, but leaves the window as it is.)
Public Sub PutExtent(ByVal Handle As LongLong, ByVal Wide As Long, ByVal High As Long)
    Dim f(0 To 3) As Long
    If Win32.IsZoomed(Handle) <> 0 Or Win32.IsIconic(Handle) <> 0 Then Exit Sub
    WindowFrame Handle, f
    SetWindowPos Handle, 0, 0, 0, Wide + f(0) + f(2), High + f(1) + f(3), 1046
    ' SWP_NOMOVE, SWP_NOZORDER, SWP_NOACTIVATE; SWP_NOSENDCHANGING: GDK would still hold it to the smallest size that it had before
End Sub

' The buttons and the icon of its title: bits 1 ControlBox, 2 minimize, 4 maximize.
Public Sub PutBoxes(ByVal Handle As LongLong, ByVal Boxes As Long, ByVal InBar As Boolean)
    Dim s As LongLong, x As LongLong
    s = GetWindowLongPtrW(Handle, -16) And Not &HB0000^
    If (Boxes And 1) <> 0 Then s = s Or &H80000^
    If (Boxes And 3) = 3 Then s = s Or &H20000^
    If (Boxes And 5) = 5 Then s = s Or &H10000^
    SetWindowLongPtrW Handle, -16, s
    x = GetWindowLongPtrW(Handle, -20) And Not &H40080^
    If InBar Then x = x Or &H40000^ Else x = x Or &H80^
    SetWindowLongPtrW Handle, -20, x
    SetWindowPos Handle, 0, 0, 0, 0, 0, 55
End Sub

' (PutBoxes did it.)
Public Sub PutBar(ByVal Window As LongLong, ByVal InBar As Boolean)
End Sub

' (GtkBoxBegins gives a box its owner.)
Public Sub BoxOver(ByVal Handle As LongLong)
End Sub

' A window does not take part while another one is answered.
Public Sub HoldWindow(ByVal Handle As LongLong, ByVal Held As Boolean)
    If Handle <> 0 Then EnableWindow Handle, IIf(Held, 0, 1)
End Sub

' ---- OLE drag and drop (GtkOle.bas)

' GDK's own is not to be asked about this window.
Public Sub NoDrops(ByVal Handle As LongLong)
    GtkRun AddressOf Revokes, Handle
End Sub

Private Function Revokes(ByVal Handle As LongPtr) As Long
    RevokeDragDrop Handle
End Function

' The mouse button that is held: MK_..., or 0.
Public Function HeldButton() As Long
    ' (GTK's windows are another thread's: GetKeyState knows nothing of them here)
    If IsDown(1) Then
        HeldButton = 1
    ElseIf IsDown(2) Then
        HeldButton = 2
    ElseIf GetAsyncKeyState(4) < 0 Then
        HeldButton = 16
    End If
End Function

Private Function IsDown(ByVal Button As Long) As Boolean
    If Win32.GetSystemMetrics(23) <> 0 Then Button = 3 - Button      ' SM_SWAPBUTTON
    IsDown = GetAsyncKeyState(Button) < 0
End Function

' While Windows dragged, the button went up: GDK hears that now, far from everything. True: GTK will tell it.
Public Function ButtonLost(ByVal Handle As LongLong, ByVal Button As Long) As Long
    PostMessageW Handle, IIf(Button = 1, 514, IIf(Button = 2, 517, 520)), 0, &H80008000^
    ButtonLost = 1
End Function

' The window at a place of the screen, in pixels.
Public Function TopWindowAt(ByVal X As Long, ByVal Y As Long) As LongLong
    Dim p(0 To 1) As Long
    p(0) = X: p(1) = Y
    TopWindowAt = Win32.WindowFromPoint(MemLongLong(VarPtr(p(0))))
End Function

' A place of the screen becomes one in the window.
Public Sub ToClient(ByVal Handle As LongLong, ByRef X As Long, ByRef Y As Long)
    Dim p(0 To 1) As Long
    p(0) = X: p(1) = Y
    Win32.ScreenToClient Handle, VarPtr(p(0))
    X = p(0): Y = p(1)
End Sub

' ---------------------------------------------------------------- who wakes whom

' On GTK's thread, before anybody calls it.
Public Sub ServeStart()
    Dim wc(0 To 9) As LongLong, name As String
    name = "UBE.GtkCalls"
    ReDim mEvents(0 To 15)
    MemLong(VarPtr(wc(0))) = 80
    wc(1) = AddressOf RingProc
    wc(3) = SysInstance()
    wc(8) = StrPtr(name)
    RegisterClassExW VarPtr(wc(0))
    mRing = CreateWindowExW(0, StrPtr(name), 0, 0, 0, 0, 0, 0, -3, 0, SysInstance(), 0)       ' HWND_MESSAGE
    If mRing = 0 Then RaiseNumber 7
End Sub

Private Function RingProc(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    If Msg = WM_SERVE Then GtkServe Else RingProc = DefWindowProcW(hWnd, Msg, W, L)
End Function

' OLE's drag wants the mouse, which a window of GTK's thread has: for as long as it lasts the two threads have one state of keys and mouse. (Not longer: in such a
' pair a busy thread holds up what the user does to the other.)
Public Function JoinInput(ByVal Joined As Boolean) As Boolean
    JoinInput = AttachThreadInput(Win32.GetCurrentThreadId(), GetWindowThreadProcessId(mRing, 0), IIf(Joined, 1, 0)) <> 0
End Function

' A call waits for GTK's thread.
' Esc went to GTK's window, on another thread than the loop of the drag (DoDragDrop), which looks for it among its own messages.
Public Sub EscapeDrag()
    PostMessageW MainWindow, 256, 27, 1                          ' WM_KEYDOWN
End Sub

Public Sub RingGtk()
    PostMessageW mRing, WM_SERVE, 0, 0
End Sub

' On it: more of them wait, but GTK draws first.
Public Sub RingLater()
    Dim id As Long
    id = g_idle_add_full(121, AddressOf OnLater, 0, 0)          ' (GDK draws with 120)
End Sub

Private Function OnLater(ByVal Data As LongPtr) As Long
    GtkServe
End Function

' Waits until the number at Done is 1, and makes it 2 meanwhile. What other threads send to this one's windows is answered: GTK's may be one of them, as it moves
' and activates windows that belong together.
Public Sub Sleeps(ByVal Done As LongLong, ByVal Bell As LongLong)
    Dim h As LongLong, m(0 To 5) As LongLong
    SysLockEnter mLock
    If mEventCount > 0 Then mEventCount = mEventCount - 1: h = mEvents(mEventCount)
    SysLockLeave mLock
    If h = 0 Then h = CreateEventW(0, 0, 0, 0)
    MemLongLong(Bell) = h
    If AtomicCompareExchange(MemLong(Done), 2, 0) = 0 Then
        ' (also when it is 1 by now: the event comes, and is not to be left for the next one)
        Do While MsgWaitForMultipleObjects(1, VarPtr(h), 0, -1, 64) <> 0                      ' QS_SENDMESSAGE
            Win32.PeekMessageW VarPtr(m(0)), 0, 0, 0, 64 * 65536                              ' PM_QS_SENDMESSAGE, PM_NOREMOVE
        Loop
    End If
    SysLockEnter mLock
    If mEventCount > UBound(mEvents) Then ReDim Preserve mEvents(0 To 2 * mEventCount)
    mEvents(mEventCount) = h
    mEventCount = mEventCount + 1
    SysLockLeave mLock
End Sub

Public Sub Wakes(ByVal Done As LongLong, ByVal Bell As LongLong)
    SetEvent Bell
End Sub
