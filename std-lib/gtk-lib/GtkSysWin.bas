Attribute VB_Name = "GtkSys"
' GTK's work on Windows (GtkSysLin.bas has the same procedures for Linux). GTK has no loop of its own here: a hidden window does what GLib's main
' context has to do, after each message that the thread takes, and when one of GLib's handles or its next time is due. So it goes on in every loop
' there is, also those of Windows (MsgBox, menus, a window that is dragged), none of them is changed, and a thread without work sleeps.
' GDK takes all messages from the thread's queue while it works, also those of other windows. So GTK gets no turn while the next message is one of
' theirs: the loop takes that first. What still comes in between is given to its window at once, as the loop would do it (Deliver).
Option Explicit

Private Declare Function RegisterClassExW Lib "user32" (ByVal wc As LongPtr) As Integer
Private Declare Function CreateWindowExW Lib "user32" (ByVal ex As Long, ByVal cls As LongPtr, ByVal title As LongPtr, ByVal style As Long, ByVal x As Long, ByVal y As Long, _
    ByVal w As Long, ByVal h As Long, ByVal parent As LongPtr, ByVal menu As LongPtr, ByVal inst As LongPtr, ByVal param As LongPtr) As LongPtr
Private Declare Function DefWindowProcW Lib "user32" (ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
Private Declare Function PostMessageW Lib "user32" (ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As Long
Private Declare Function GetMessageW Lib "user32" (ByVal Msg As LongPtr, ByVal hWnd As LongPtr, ByVal First As Long, ByVal Last As Long) As Long
Private Declare Function TranslateMessage Lib "user32" (ByVal Msg As LongPtr) As Long
Private Declare Function DispatchMessageW Lib "user32" (ByVal Msg As LongPtr) As LongPtr
Private Declare Function SetWindowsHookExW Lib "user32" (ByVal id As Long, ByVal proc As LongPtr, ByVal inst As LongPtr, ByVal thread As Long) As LongPtr
Private Declare Function CallNextHookEx Lib "user32" (ByVal hook As LongPtr, ByVal code As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
Private Declare Function GetClassNameW Lib "user32" (ByVal hWnd As LongPtr, ByVal text As LongPtr, ByVal room As Long) As Long
Private Declare Function SetWindowPos Lib "user32" (ByVal h As LongPtr, ByVal after As LongPtr, ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal hh As Long, ByVal flags As Long) As Long
Private Declare Function GetWindowRect Lib "user32" (ByVal h As LongPtr, ByVal place As LongPtr) As Long
Private Declare Function GetClientRect Lib "user32" (ByVal h As LongPtr, ByVal place As LongPtr) As Long
Private Declare Function EnableWindow Lib "user32" (ByVal h As LongPtr, ByVal isOn As Long) As Long
Private Declare Function GetWindowLongPtrW Lib "user32" (ByVal h As LongPtr, ByVal at As Long) As LongPtr
Private Declare Function SetWindowLongPtrW Lib "user32" (ByVal h As LongPtr, ByVal at As Long, ByVal v As LongPtr) As LongPtr
Private Declare Function GetKeyboardState Lib "user32" (ByVal keys As LongPtr) As Long
Private Declare Function SetKeyboardState Lib "user32" (ByVal keys As LongPtr) As Long
Private Declare Function IsDialogMessageW Lib "user32" (ByVal h As LongPtr, ByVal Msg As LongPtr) As Long
Private Declare Function GetGUIThreadInfo Lib "user32" (ByVal thread As Long, ByVal info As LongPtr) As Long
Private Declare Function GetUpdateRgn Lib "user32" (ByVal h As LongPtr, ByVal rgn As LongPtr, ByVal erase_ As Long) As Long
Private Declare Function ValidateRect Lib "user32" (ByVal h As LongPtr, ByVal place As LongPtr) As Long
Private Declare Function GetCurrentThreadId Lib "kernel32" () As Long
Private Declare Function CreateEventW Lib "kernel32" (ByVal security As LongPtr, ByVal manual As Long, ByVal isOn As Long, ByVal name As LongPtr) As LongPtr
Private Declare Function RegisterWaitForSingleObject Lib "kernel32" (ByVal wait As LongPtr, ByVal handle As LongPtr, ByVal proc As LongPtr, ByVal data As LongPtr, _
    ByVal ms As Long, ByVal flags As Long) As Long
Private Declare Function UnregisterWaitEx Lib "kernel32" (ByVal wait As LongPtr, ByVal done As LongPtr) As Long
Private Declare Function gdk_win32_surface_get_handle Lib "~gtk" (ByVal surface As LongPtr) As LongPtr
Private Declare Function g_setenv Lib "~glib" (ByVal name As LongPtr, ByVal value As LongPtr, ByVal overwrite As Long) As Long

Private Declare Function RevokeDragDrop Lib "ole32" (ByVal hWnd As LongPtr) As Long

Private Const WM_WORK As Long = 32845
Private Const KEEPS As Long = 36         ' LongLongs of a kept message: window, message, wParam, lParam, the 256 bytes of the keys' state
Private Const HANDLES As Long = 16       ' the most of GLib's that are waited for (GtkData.Turn 1 gives no more)
Private mTurn As LongLong
Private mWin As LongLong
Private mHook As LongLong
Private mSentHook As LongLong
Private mInside As Long                  ' GDK may be taking messages now
Private mAsked As Boolean                ' WM_WORK is on its way
Private mWaits(0 To 15) As LongLong      ' HANDLES: the system's waits for GLib's handles and its next time
Private mWaitCount As Long
Private mNever As LongLong               ' an event that never comes
Private mForms As LongLong
Private mLooks As Boolean                ' this turn leaves the other windows' messages to the loop
Private mWorked As LongLong              ' the last turn (SysMilliseconds)
Private mKept() As LongLong              ' messages of other windows that GDK took and that have to wait
Private mKeptCount As Long
Private mQuit As Boolean                 ' and WM_QUIT
Private mQuitCode As Long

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

' A window does not take part while another one is answered.
Public Sub HoldWindow(ByVal Handle As LongLong, ByVal Held As Boolean)
    If Handle <> 0 Then EnableWindow Handle, IIf(Held, 0, 1)
End Sub

' ---- OLE drag and drop (GtkOle.bas)

' GDK's own is not to be asked about this window.
Public Sub NoDrops(ByVal Handle As LongLong)
    RevokeDragDrop Handle
End Sub

' The mouse button that is held: MK_..., or 0.
Public Function HeldButton() As Long
    If Win32.GetKeyState(1) < 0 Then
        HeldButton = 1
    ElseIf Win32.GetKeyState(2) < 0 Then
        HeldButton = 2
    ElseIf Win32.GetKeyState(4) < 0 Then
        HeldButton = 16
    End If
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

' ---------------------------------------------------------------- the loop

Public Sub GuestStart(ByVal Turn As LongPtr)
    Dim wc(0 To 9) As LongLong, name As String
    mTurn = Turn
    name = "UBE.Guest"
    ReDim mKept(0 To 8 * KEEPS - 1)
    mNever = CreateEventW(0, 1, 0, 0)
    MemLong(VarPtr(wc(0))) = 80
    wc(1) = AddressOf HiddenProc
    wc(3) = SysInstance()
    wc(8) = StrPtr(name)
    RegisterClassExW VarPtr(wc(0))
    mWin = CreateWindowExW(0, StrPtr(name), 0, 0, 0, 0, 0, 0, -3, 0, SysInstance(), 0)       ' HWND_MESSAGE
    mHook = SetWindowsHookExW(3, AddressOf OnGet, 0, GetCurrentThreadId())                   ' WH_GETMESSAGE
    mSentHook = SetWindowsHookExW(12, AddressOf OnSent, 0, GetCurrentThreadId())             ' WH_CALLWNDPROCRET
    Ask
End Sub

' GTK gets a turn with the next messages. (Once before a loop: after that each message that is taken asks.)
Public Sub Ask()
    If mAsked Then Exit Sub
    mAsked = True
    PostMessageW mWin, WM_WORK, 0, 0
End Sub

' While the thread waits for another one and takes only what draws: GTK's work that waits is done. True: there was some.
Public Function DrawWork() As Boolean
    Dim m(0 To 5) As LongLong
    If mWin = 0 Then Exit Function
    If Win32.PeekMessageW(VarPtr(m(0)), mWin, 0, 0, 1) = 0 Then Exit Function
    DispatchMessageW VarPtr(m(0))
    DrawWork = True
End Function

' Around code of the program that GTK calls: it may have loops of its own, whose messages are theirs.
Public Function EnterCode() As Long
    EnterCode = mInside
    mInside = 0
End Function

Public Sub LeaveCode(ByVal Was As Long)
    mInside = Was
End Sub

Private Function HiddenProc(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    If Msg = WM_WORK Then
        mAsked = False
        If mInside = 0 Then Work                             ' (else GDK took it, and the turn that it is in looks for more at its end)
    Else
        HiddenProc = DefWindowProcW(hWnd, Msg, W, L)
    End If
End Function

Private Sub Work()
    Dim r As Long, wait As Long, h As LongLong, f(0 To 32) As LongLong, m(0 To 5) As LongLong
    Step True
    wait = ComCall(mTurn, -1, 1, VarPtr(f(0)))
    For r = 0 To mWaitCount - 1
        UnregisterWaitEx mWaits(r), 0
    Next
    mWaitCount = 0
    If wait = 0 Then
        ' (a message that waits asks when the loop takes it; a posted one of this window would come before keys, the mouse and painting)
        If Not GtkHolds Then If Win32.PeekMessageW(VarPtr(m(0)), 0, 0, 0, 0) <> 0 Then Exit Sub
        Ask
        Exit Sub
    End If
    For r = 0 To f(0) - 1
        h = f(1 + 2 * r)
        If h <> 19981206 And mWaitCount < HANDLES Then WaitFor h, wait: wait = -1             ' (G_WIN32_MSG_HANDLE: a message, which a hook sees)
    Next
    If wait > 0 Then WaitFor mNever, wait
End Sub

' GLib's handle, or Milliseconds (-1: any time), on a thread of the system.
Private Sub WaitFor(ByVal Handle As LongLong, ByVal Milliseconds As Long)
    If RegisterWaitForSingleObject(VarPtr(mWaits(mWaitCount)), Handle, AddressOf OnWait, mWin, Milliseconds, 8) <> 0 Then mWaitCount = mWaitCount + 1  ' WT_EXECUTEONLYONCE
End Sub

' GTK does what waits. Looks: as long as no other window's message is the next one.
Private Sub Step(ByVal Looks As Boolean)
    Dim n As Long, was As Long, r As Long, before As Boolean, old() As LongLong
    was = mInside: before = mLooks
    mInside = 1: mLooks = Looks And Not GtkHolds
    n = ComCall(mTurn, -1, 0, 0^)
    mInside = was: mLooks = before
    If mQuit Then mQuit = False: Win32.PostQuitMessage mQuitCode
    If mKeptCount = 0 Or GtkHolds Then Exit Sub
    old = mKept
    n = mKeptCount: mKeptCount = 0
    For r = 0 To n - 1
        GiveKept VarPtr(old(r * KEEPS))
    Next
End Sub

' GtkData.Turn, before each thing that GTK does. Keys and the mouse of other windows come first, whatever it has to do; their other messages do so for
' 10 milliseconds, as they may come without an end.
Public Function MayStep() As Boolean
    Dim m(0 To 5) As LongLong
    MayStep = True
    If mLooks Then
        If Win32.PeekMessageW(VarPtr(m(0)), 0, 0, 0, 0) <> 0 Then
            If m(0) <> 0 And m(0) <> mWin Then
                If Not IsGdk(m(0)) Then MayStep = Not IsInput(MemLong(VarPtr(m(1)))) And SysMilliseconds() - mWorked >= 10
            End If
        End If
    End If
    If MayStep Then mWorked = SysMilliseconds()
End Function

Private Function IsInput(ByVal Msg As Long) As Boolean
    IsInput = (Msg >= 256 And Msg <= 265) Or (Msg >= 512 And Msg <= 526) Or (Msg >= 160 And Msg <= 173)
End Function

' Another thread calls (FormData.FormDoor).
Private Function IsRing(ByVal Msg As LongLong) As Boolean
    IsRing = MemLong(Msg + 8) = FormData.RING And MemLongLong(Msg) = MainWindow
End Function

' A message of another window, which GDK took: what the loop would do with it. This is inside GetMessage's hook: the keys' state is the message's.
Private Sub Deliver(ByVal Msg As LongLong)
    Dim was As Long, h As LongLong, c(0 To 7) As Integer
    was = mInside
    mInside = 0
    If MemLong(Msg + 8) >= 256 And MemLong(Msg + 8) <= 265 Then
        h = Win32.GetAncestor(MemLongLong(Msg), 2)                                            ' GA_ROOT
        If GetClassNameW(h, VarPtr(c(0)), 8) <> 6 Or c(0) <> 35 Then h = 0                    ' "#32770": MsgBox, a dialog of Windows
    End If
    If h <> 0 Then h = IsDialogMessageW(h, Msg)
    If h = 0 Then ObjDefault FormMessage, Msg, 0
    mInside = was
End Sub

' It is not given now: the program waits for another thread, a loop of Windows (a menu, a scroll bar that is held) looks for it in the queue, or messages
' of its kind may come faster than they are done: GDK would never see the queue empty.
Private Sub Keep(ByVal Msg As LongLong)
    Dim at As Long, i As Long
    If MemLong(Msg + 8) = 275 Or IsRing(Msg) Then                        ' (one of each is enough)
        For i = 0 To mKeptCount - 1
            at = i * KEEPS
            If mKept(at) = MemLongLong(Msg) And mKept(at + 1) = MemLong(Msg + 8) And mKept(at + 2) = MemLongLong(Msg + 16) Then Exit Sub
        Next
    End If
    If MemLong(Msg + 8) = 15 Then i = KeepPaint(Msg): If i = 0 Then Exit Sub
    at = mKeptCount * KEEPS
    If at > UBound(mKept) Then ReDim Preserve mKept(0 To 2 * at - 1)
    mKept(at) = MemLongLong(Msg): mKept(at + 1) = MemLong(Msg + 8)
    mKept(at + 2) = MemLongLong(Msg + 16): mKept(at + 3) = MemLongLong(Msg + 24)
    GetKeyboardState VarPtr(mKept(at + 4))
    mKeptCount = mKeptCount + 1
End Sub

' WM_PAINT comes until the window has nothing to be drawn: what that is, is kept instead of W. 0: there was nothing, or nothing more.
Private Function KeepPaint(ByVal Msg As LongLong) As Long
    Dim h As LongLong, g As LongLong, i As Long
    h = MemLongLong(Msg)
    g = Win32.CreateRectRgn(0, 0, 0, 0)
    KeepPaint = GetUpdateRgn(h, g, 0) > 1                                     ' NULLREGION
    If KeepPaint <> 0 Then
        MemLongLong(Msg + 16) = g
        ValidateRect h, 0
        Exit Function
    End If
    Win32.DeleteObject g
    For i = 0 To mKeptCount - 1                                               ' (the frame, or a window that asked for the message itself)
        If mKept(i * KEEPS) = h And mKept(i * KEEPS + 1) = 15 Then DefWindowProcW h, 15, 0, 0: Exit Function
    Next
    Deliver Msg
End Function

Private Sub GiveKept(ByVal From As LongLong)
    Dim m(0 To 5) As LongLong, keys(0 To 31) As LongLong, k As Long
    k = MemLong(From + 8)
    If k = 15 Then
        Win32.RedrawWindow MemLongLong(From), 0, MemLongLong(From + 16), 5                    ' RDW_INVALIDATE, RDW_ERASE
        Win32.DeleteObject MemLongLong(From + 16)
        Exit Sub
    End If
    If k = 275 Or IsRing(From) Or LoopHolds() Then
        PostMessageW MemLongLong(From), k, MemLongLong(From + 16), MemLongLong(From + 24)
        Exit Sub
    End If
    m(0) = MemLongLong(From): m(1) = k: m(2) = MemLongLong(From + 16): m(3) = MemLongLong(From + 24)
    GetKeyboardState VarPtr(keys(0))
    SetKeyboardState From + 32
    Deliver VarPtr(m(0))
    SetKeyboardState VarPtr(keys(0))
End Sub

Private Function LoopHolds() As Boolean
    Dim i(0 To 8) As LongLong                                 ' GUITHREADINFO: flags at 4, the window that holds the mouse at 24
    MemLong(VarPtr(i(0))) = 72
    If GetGUIThreadInfo(GetCurrentThreadId(), VarPtr(i(0))) = 0 Then Exit Function
    LoopHolds = (MemLong(VarPtr(i(0)) + 4) And 30) <> 0       ' GUI_INMOVESIZE, GUI_INMENUMODE, GUI_SYSTEMMENUMODE, GUI_POPUPMENUMODE
    If i(3) <> 0 Then If Not IsGdk(i(3)) Then LoopHolds = True
End Function

' (on a thread of the system)
Private Sub OnWait(ByVal Window As LongPtr, ByVal TimedOut As Byte)
    PostMessageW Window, WM_WORK, 0, 0
End Sub

Private Function IsGdk(ByVal hWnd As LongLong) As Boolean
    Dim c(0 To 3) As Integer
    If GetClassNameW(hWnd, VarPtr(c(0)), 4) < 3 Then Exit Function
    IsGdk = (c(0) Or 32) = 103 And (c(1) Or 32) = 100 And (c(2) Or 32) = 107
End Function

' A message was taken from the queue, by whoever.
Private Function OnGet(ByVal Code As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Dim h As LongLong, m As Long, c(0 To 5) As LongLong
    If Code >= 0 And W = 1 Then
        h = MemLongLong(L): m = MemLong(L + 8)
        If mInside = 0 Then
            If h <> mWin Then Ask
        ElseIf m = 18 Then
            mQuit = True: mQuitCode = MemLong(L + 16)
        ElseIf h <> 0 And h <> mWin And m <> 0 Then
            If Not IsGdk(h) Then
                c(0) = h: c(1) = MemLongLong(L + 8): c(2) = MemLongLong(L + 16): c(3) = MemLongLong(L + 24): c(4) = MemLongLong(L + 32): c(5) = MemLongLong(L + 40)
                MemLong(L + 8) = 0                                          ' WM_NULL for GDK
                If m = 275 Or IsRing(VarPtr(c(0))) Or SysMilliseconds() - mWorked > 20 Then
                    Keep VarPtr(c(0))
                ElseIf m = 15 Then                                          ' WM_PAINT: drawing goes on while the program waits
                    Deliver VarPtr(c(0))
                ElseIf GtkHolds Then
                    Keep VarPtr(c(0))
                ElseIf IsInput(m) And LoopHolds() Then
                    Keep VarPtr(c(0))
                Else
                    Deliver VarPtr(c(0))
                End If
            End If
        End If
    End If
    OnGet = CallNextHookEx(mHook, Code, W, L)
End Function

' One was sent straight to a window of GDK (CWPRETSTRUCT: the window at 32).
Private Function OnSent(ByVal Code As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    If Code >= 0 And mInside = 0 And Not mAsked Then If IsGdk(MemLongLong(L + 32)) Then Ask
    OnSent = CallNextHookEx(mSentHook, Code, W, L)
End Function

' A message for DoEvents and the like in a program without other forms (0: they are done).
Public Sub OneMessage(ByVal Msg As LongLong)
    If Msg = 0 Then Exit Sub
    TranslateMessage Msg
    DispatchMessageW Msg
End Sub

' Before a form is shown: the program runs while there is one.
Public Sub GuestLoop()
    Dim own As LongLong
    own = AddressOf RunAll
    If FormLoop <> own Then mForms = FormLoop: FormLoop = own
End Sub

Private Function RunAll(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    If Block = -1 Then RunAll = Loaded(): Exit Function
    If GtkThread <> SysThreadId() Then Exit Function
    If Block = -2 Then RunAll = Loaded() + 1: Exit Function
    Ask
    Do While Loaded() > 0
        GuestWait
    Loop
End Function

Private Function Loaded() As Long
    GuestLoop                                                 ' (the first other form may have come since)
    Loaded = ComCall(mTurn, -1, 9, 0^)
    If mForms <> 0 Then Loaded = Loaded + ComCall(mForms, -1, -1, 0^, 0^)
End Function

' Waits for a message and does what it says.
Public Sub GuestWait()
    Dim m(0 To 5) As LongLong
    If GetMessageW(VarPtr(m(0)), 0, 0, 0) <= 0 Then Exit Sub
    ObjDefault FormMessage, VarPtr(m(0)), 0
End Sub

' DoEvents: until nothing waits.
Public Sub GuestTurn()
    Step False
    Ask
End Sub
