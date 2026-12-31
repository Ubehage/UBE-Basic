Attribute VB_Name = "GtkSys"
' GTK's work on Windows (GtkSysLin.bas has the same procedures for Linux). GTK has no loop of its own here: a hidden window does what GLib's main
' context has to do, whenever a message or GLib's own timer says so. So it goes on in every loop there is, also those of Windows (MsgBox, menus,
' a window that is dragged), and none of them is changed.
' GDK takes all messages from the thread's queue while it works, also those that are not its own; keys and the mouse of other windows are put back
' then, so that the loop they are for sees them.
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
Private Declare Function SetTimer Lib "user32" (ByVal h As LongPtr, ByVal id As LongPtr, ByVal ms As Long, ByVal proc As LongPtr) As LongPtr
Private Declare Function KillTimer Lib "user32" (ByVal h As LongPtr, ByVal id As LongPtr) As Long
Private Declare Function GetQueueStatus Lib "user32" (ByVal flags As Long) As Long
Private Declare Function GetCurrentThreadId Lib "kernel32" () As Long
Private Declare Function RegisterWaitForSingleObject Lib "kernel32" (ByVal wait As LongPtr, ByVal handle As LongPtr, ByVal proc As LongPtr, ByVal data As LongPtr, _
    ByVal ms As Long, ByVal flags As Long) As Long
Private Declare Function UnregisterWaitEx Lib "kernel32" (ByVal wait As LongPtr, ByVal done As LongPtr) As Long
Private Declare Function LoadLibraryExW Lib "kernel32" (ByVal path As LongPtr, ByVal none As LongPtr, ByVal flags As Long) As LongPtr
Private Declare Function FreeLibrary Lib "kernel32" (ByVal h As LongPtr) As Long
Private Declare Function SearchPathW Lib "kernel32" (ByVal path As LongPtr, ByVal file As LongPtr, ByVal ending As LongPtr, ByVal room As Long, ByVal buffer As LongPtr, ByVal part As LongPtr) As Long
Private Declare Function gdk_win32_surface_get_handle Lib "~gtk" (ByVal surface As LongPtr) As LongPtr
Private Declare Function g_setenv Lib "~glib" (ByVal name As LongPtr, ByVal value As LongPtr, ByVal overwrite As Long) As Long

Private Declare Function RevokeDragDrop Lib "ole32" (ByVal hWnd As LongPtr) As Long

Private Const WM_WORK As Long = 32845
Private mTurn As LongLong
Private mWin As LongLong
Private mHook As LongLong
Private mSentHook As LongLong
Private mInside As Long                  ' GDK may be taking messages now
Private mAsked As Boolean                ' WM_WORK is on its way
Private mWait As LongLong
Private mForms As LongLong
Private mKept() As LongLong              ' messages of other windows that GDK took: window, message, wParam, lParam
Private mKeptCount As Long

' ---------------------------------------------------------------- what is different here

' The files of ~Name, the one to be named in an error first: those of gvsbuild, then those of MSYS2.
Public Function GtkFiles(ByRef Name As String) As String
    Select Case Name
    Case "gtk": GtkFiles = "gtk-4-1.dll|libgtk-4-1.dll"
    Case "glib": GtkFiles = "glib-2.0-0.dll|libglib-2.0-0.dll"
    Case "gobject": GtkFiles = "gobject-2.0-0.dll|libgobject-2.0-0.dll"
    Case "gio": GtkFiles = "gio-2.0-0.dll|libgio-2.0-0.dll"
    End Select
End Function

' The file that is missing when File cannot be loaded: itself or one that it needs. Windows does not say which; so the files are asked what they need
' (the import directory of each; none of them runs).
Public Function MissingFile(ByRef File As String) As String
    Dim seen As String
    MissingFile = MissingIn(File, seen)
End Function

Private Function MissingIn(ByVal File As String, ByRef Seen As String) As String
    Dim path As String, n As Long, h As LongLong, base As LongLong, p As LongLong
    If InStr(1, Seen, "|" & File & "|", vbTextCompare) > 0 Then Exit Function
    Seen = Seen & "|" & File & "|"
    If LCase$(Left$(File, 7)) = "api-ms-" Or LCase$(Left$(File, 7)) = "ext-ms-" Then Exit Function      ' (names that Windows itself resolves)
    path = String$(1024, 0)
    n = SearchPathW(0, StrPtr(File), 0, 1024, StrPtr(path), 0)
    If n = 0 Then MissingIn = File: Exit Function
    path = Left$(path, n)
    If InStr(1, path, Environ$("SystemRoot") & "\", vbTextCompare) = 1 Then Exit Function
    h = LoadLibraryExW(StrPtr(path), 0, 32)                 ' LOAD_LIBRARY_AS_IMAGE_RESOURCE: mapped as when it runs
    If h = 0 Then Exit Function
    base = h And -4^
    p = base + MemLong(base + 60)                           ' the PE header; the directory of imports is the second one
    If MemInteger(p + 24) = 523 Then
        n = MemLong(p + 144)
        If n <> 0 Then
            p = base + n
            Do While MemLong(p + 12) <> 0 And MissingIn = ""
                MissingIn = MissingIn(GtkText(base + MemLong(p + 12)), Seen)
                p = p + 20
            Loop
        End If
    End If
    FreeLibrary h
End Function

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

' How many pixels one of GTK's units has.
Public Function GtkScale() As Double
    GtkScale = ScreenDpi() \ 96
    If GtkScale < 1 Then GtkScale = 1
End Function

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

' (Linux: a selection made by code stays.)
Public Sub KeepChoice(ByVal Thing As LongLong, ByVal Lines As Boolean, ByVal First As Long, ByVal Last As Long, ByVal Window As LongLong)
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
    ReDim mKept(0 To 63)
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
        Work
    ElseIf Msg = 275 Then
        KillTimer mWin, 1
        mAsked = False
        Ask
    Else
        HiddenProc = DefWindowProcW(hWnd, Msg, W, L)
    End If
End Function

Private Sub Work()
    Dim n As Long, was As Long, r As Long, wait As Long, h As LongLong, f(0 To 32) As LongLong
    mAsked = False
    was = mInside
    mInside = 1
    n = ComCall(mTurn, -1, 0, 0^)
    mInside = was
    If was = 0 And Not GtkHolds Then
        n = mKeptCount: mKeptCount = 0
        For r = 0 To n - 1
            PostMessageW mKept(4 * r), mKept(4 * r + 1), mKept(4 * r + 2), mKept(4 * r + 3)
        Next
    End If
    wait = ComCall(mTurn, -1, 1, VarPtr(f(0)))
    If mWait <> 0 Then UnregisterWaitEx mWait, 0: mWait = 0
    If wait = 0 Then
        ' (a posted message comes before keys, the mouse and painting: those must have their turn)
        If GetQueueStatus(39) = 0 Then Ask Else mAsked = True: SetTimer mWin, 1, 10, 0        ' QS_KEY, QS_MOUSE, QS_PAINT
        Exit Sub
    End If
    For r = 0 To f(0) - 1
        If f(1 + 2 * r) <> 19981206 Then h = f(1 + 2 * r): Exit For                          ' (G_WIN32_MSG_HANDLE: a message, which a hook sees)
    Next
    If h <> 0 Then
        RegisterWaitForSingleObject VarPtr(mWait), h, AddressOf OnWait, mWin, wait, 8        ' WT_EXECUTEONLYONCE
    ElseIf wait > 0 Then
        SetTimer mWin, 1, wait, 0
    End If
End Sub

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
    Dim h As LongLong, m As Long
    If Code >= 0 And W = 1 Then
        h = MemLongLong(L): m = MemLong(L + 8)
        If mInside = 0 Then
            If h <> mWin Then Ask
        ElseIf h <> 0 And h <> mWin Then
            Select Case m
            Case 256 To 265, 512 To 526, 275, FormData.RING
                ' (a timer only while the program waits; a call of another thread comes when GTK is done)
                If m = 275 And Not GtkHolds Then
                ElseIf m = FormData.RING And h <> MainWindow Then
                ElseIf Not IsGdk(h) Then
                    If 4 * mKeptCount + 3 > UBound(mKept) Then ReDim Preserve mKept(0 To 8 * mKeptCount + 7)
                    mKept(4 * mKeptCount) = h: mKept(4 * mKeptCount + 1) = m
                    mKept(4 * mKeptCount + 2) = MemLongLong(L + 16): mKept(4 * mKeptCount + 3) = MemLongLong(L + 24)
                    mKeptCount = mKeptCount + 1
                    MemLong(L + 8) = 0
                End If
            End Select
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
    Ask
    If GetMessageW(VarPtr(m(0)), 0, 0, 0) <= 0 Then Exit Sub
    ObjDefault FormMessage, VarPtr(m(0)), 0
End Sub

' DoEvents: until nothing waits.
Public Sub GuestTurn()
    Dim n As Long, was As Long
    was = mInside
    mInside = 1
    n = ComCall(mTurn, -1, 0, 0^)
    mInside = was
    Ask
End Sub
