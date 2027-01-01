Attribute VB_Name = "GtkSys"
' GTK's work on Linux (GtkSysWin.bas has the same procedures for Windows): how its thread and those that call it wake each other, and what GTK has no call for.
' All that this asks X goes over GDK's connection, so on GTK's thread ("~x11").
' GTK uses X11, also in a Wayland session: only there a program can say where its windows are.
Option Explicit

Private Declare Function gdk_x11_surface_get_xid Lib "~gtk*" (ByVal surface As LongPtr) As LongPtr
Private Declare Function gdk_x11_display_get_xdisplay Lib "~gtk*" (ByVal display As LongPtr) As LongPtr
Private Declare Sub gdk_x11_surface_set_skip_taskbar_hint Lib "~gtk" (ByVal surface As LongPtr, ByVal skips As Long)
Private Declare Sub gdk_x11_surface_set_skip_pager_hint Lib "~gtk" (ByVal surface As LongPtr, ByVal skips As Long)
Private Declare Sub gdk_x11_surface_set_frame_sync_enabled Lib "~gtk" (ByVal surface As LongPtr, ByVal isOn As Long)
Private Declare Function XDefaultScreen Lib "~x11" (ByVal dpy As LongPtr) As Long
Private Declare Function XDisplayWidth Lib "~x11" (ByVal dpy As LongPtr, ByVal screen As Long) As Long
Private Declare Function XDisplayHeight Lib "~x11" (ByVal dpy As LongPtr, ByVal screen As Long) As Long
Private Declare Function XDefaultRootWindow Lib "~x11" (ByVal dpy As LongPtr) As LongPtr
Private Declare Function XCreateSimpleWindow Lib "~x11" (ByVal dpy As LongPtr, ByVal parent As LongPtr, ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long, _
    ByVal border As Long, ByVal lineColor As LongPtr, ByVal backColor As LongPtr) As LongPtr
Private Declare Function XDestroyWindow Lib "~x11" (ByVal dpy As LongPtr, ByVal window As LongPtr) As Long
Private Declare Function XMoveWindow Lib "~x11" (ByVal dpy As LongPtr, ByVal window As LongPtr, ByVal x As Long, ByVal y As Long) As Long
Private Declare Function XGetGeometry Lib "~x11" (ByVal dpy As LongPtr, ByVal window As LongPtr, ByVal root As LongPtr, ByVal x As LongPtr, ByVal y As LongPtr, _
    ByVal w As LongPtr, ByVal h As LongPtr, ByVal border As LongPtr, ByVal depth As LongPtr) As Long
Private Declare Function XTranslateCoordinates Lib "~x11" (ByVal dpy As LongPtr, ByVal from As LongPtr, ByVal into As LongPtr, ByVal x As Long, ByVal y As Long, _
    ByVal outX As LongPtr, ByVal outY As LongPtr, ByVal child As LongPtr) As Long
Private Declare Function XInternAtom Lib "~x11" (ByVal dpy As LongPtr, ByVal name As LongPtr, ByVal onlyIfThere As Long) As LongPtr
Private Declare Function XGetWindowProperty Lib "~x11" (ByVal dpy As LongPtr, ByVal window As LongPtr, ByVal prop As LongPtr, ByVal offset As LongPtr, ByVal length As LongPtr, _
    ByVal delete As Long, ByVal kind As LongPtr, ByVal gotKind As LongPtr, ByVal gotFormat As LongPtr, ByVal count As LongPtr, ByVal after As LongPtr, ByVal data As LongPtr) As Long
Private Declare Function XChangeProperty Lib "~x11" (ByVal dpy As LongPtr, ByVal window As LongPtr, ByVal prop As LongPtr, ByVal kind As LongPtr, ByVal format As Long, _
    ByVal mode As Long, ByVal data As LongPtr, ByVal count As Long) As Long
Private Declare Function XSendEvent Lib "~x11" (ByVal dpy As LongPtr, ByVal window As LongPtr, ByVal propagate As Long, ByVal mask As LongPtr, ByVal ev As LongPtr) As Long
Private Declare Function XGetSelectionOwner Lib "~x11" (ByVal dpy As LongPtr, ByVal selection As LongPtr) As LongPtr
Private Declare Function XQueryExtension Lib "~x11" (ByVal dpy As LongPtr, ByVal name As LongPtr, ByVal code As LongPtr, ByVal firstEvent As LongPtr, ByVal firstError As LongPtr) As Long
Private Declare Function XChangeWindowAttributes Lib "~x11" (ByVal dpy As LongPtr, ByVal window As LongPtr, ByVal mask As LongPtr, ByVal values As LongPtr) As Long
Private Declare Function XGetWindowAttributes Lib "~x11" (ByVal dpy As LongPtr, ByVal window As LongPtr, ByVal attributes As LongPtr) As Long
Private Declare Function XFlush Lib "~x11" (ByVal dpy As LongPtr) As Long
Private Declare Function XFree Lib "~x11" (ByVal data As LongPtr) As Long

Private Declare Function XDeleteProperty Lib "~x11" (ByVal dpy As LongPtr, ByVal window As LongPtr, ByVal prop As LongPtr) As Long
Private Declare Function XQueryPointer Lib "~x11" (ByVal dpy As LongPtr, ByVal window As LongPtr, ByVal root As LongPtr, ByVal child As LongPtr, ByVal rootX As LongPtr, ByVal rootY As LongPtr, _
    ByVal x As LongPtr, ByVal y As LongPtr, ByVal state As LongPtr) As Long

Private Declare Function RingIdle Lib "~glib*" Alias "g_idle_add_full" (ByVal priority As Long, ByVal proc As LongPtr, ByVal data As LongPtr, ByVal notify As LongPtr) As Long        ' (from any thread)

Private Const SETTLES As LongLong = 500    ' how long a window may be on its way to a new place, in ms, when the window manager never puts it there
Private Const ANSWERS As LongLong = 1000   ' how long a window manager may take for an answer that it promised
Private mFrame(0 To 3) As Long           ' what the window manager puts around a window
Private mFrameKnown As Boolean
Private mFixes As Long                   ' the number of XFixes' event for another owner of a selection, 0 when X has none
Private mDpy As LongLong
' Of GTK's thread: the windows that were given a place last and are not there yet, where and when
Private mMoved(0 To 15) As LongLong
Private mMovedX(0 To 15) As Long
Private mMovedY(0 To 15) As Long
Private mMovedAt(0 To 15) As LongLong
Private mMovedNext As Long

' ---------------------------------------------------------------- what is different here

Public Function GtkBackend() As String
    GtkBackend = "x11"
End Function

Public Sub BeforeStart()
End Sub

Private Function GdkDpy() As LongLong
    GdkDpy = mDpy
End Function

Private Function AtomOf(ByRef Name As String) As LongLong
    AtomOf = XInternAtom(GdkDpy, U(Name), 0)
End Function

Public Sub ScreenOf(R() As Long)
    R(0) = 0: R(1) = 0
    R(2) = XDisplayWidth(GdkDpy, XDefaultScreen(GdkDpy)): R(3) = XDisplayHeight(GdkDpy, XDefaultScreen(GdkDpy))
End Sub

' _NET_FRAME_EXTENTS of a window: left, right, top, bottom, each in 8 bytes. F is left, top, right, bottom.
Private Function ReadFrame(ByVal Window As LongLong, F() As Long) As Boolean
    Dim kind As LongLong, form As Long, n As LongLong, after As LongLong, p As LongLong
    If XGetWindowProperty(GdkDpy, Window, AtomOf("_NET_FRAME_EXTENTS"), 0, 4, 0, 6, VarPtr(kind), VarPtr(form), VarPtr(n), VarPtr(after), VarPtr(p)) <> 0 Then Exit Function
    If n = 4 And form = 32 Then
        F(0) = MemLong(p): F(2) = MemLong(p + 8): F(1) = MemLong(p + 16): F(3) = MemLong(p + 24)
        ReadFrame = True
    End If
    If p <> 0 Then XFree p
End Function

' The window manager says that it knows this.
Private Function Supports(ByVal Atom As LongLong) As Boolean
    Dim kind As LongLong, form As Long, n As LongLong, after As LongLong, p As LongLong, i As Long
    If XGetWindowProperty(GdkDpy, XDefaultRootWindow(GdkDpy), AtomOf("_NET_SUPPORTED"), 0, 4096, 0, 4, VarPtr(kind), VarPtr(form), VarPtr(n), VarPtr(after), VarPtr(p)) <> 0 Then Exit Function
    If p = 0 Then Exit Function
    If form = 32 Then
        For i = 0 To n - 1
            If MemLongLong(p + i * 8^) = Atom Then Supports = True: Exit For
        Next
    End If
    XFree p
End Function

' What the frame of a window with this BorderStyle will take at the four sides. The window manager says it when it is asked (_NET_REQUEST_FRAME_EXTENTS): it puts
' it into a property of the window that asks.
Public Sub WindowFrameGuess(ByVal Border As Long, F() As Long)
    Dim w As LongLong, e(0 To 23) As LongLong, root As LongLong, i As Long, a As LongLong, ends As LongLong
    If Border = 0 Then F(0) = 0: F(1) = 0: F(2) = 0: F(3) = 0: Exit Sub
    If Not mFrameKnown Then
        a = AtomOf("_NET_REQUEST_FRAME_EXTENTS")
        If Supports(a) Then
            root = XDefaultRootWindow(GdkDpy)
            w = XCreateSimpleWindow(GdkDpy, root, 0, 0, 100, 100, 0, 0, 0)
            MemLong(VarPtr(e(0))) = 33                               ' ClientMessage
            e(4) = w: e(5) = a
            MemLong(VarPtr(e(6))) = 32
            i = XSendEvent(GdkDpy, root, 0, &H180000^, VarPtr(e(0)))    ' SubstructureNotifyMask, SubstructureRedirectMask
            i = XFlush(GdkDpy)
            ends = SysMilliseconds() + ANSWERS
            Do Until ReadFrame(w, mFrame)
                If SysMilliseconds() >= ends Then Exit Do
                Rest 1
            Loop
            XDestroyWindow GdkDpy, w
        End If
        mFrameKnown = True
    End If
    For i = 0 To 3: F(i) = mFrame(i): Next
End Sub

Private Sub Rest(ByVal Milliseconds As Long)
    Dim k As Long
    SysWaitWhile VarPtr(k), 0, Milliseconds
End Sub

' The KeyCode of a key by its symbol and X's code.
Public Function OtherKey(ByVal Symbol As Long, ByVal Code As Long) As Integer
    OtherKey = XEvents.KeyOfSym(Symbol, Code, False)
End Function

Public Function WindowHandle(ByVal Window As LongLong) As LongLong
    WindowHandle = gtk_native_get_surface(Window)
    If WindowHandle <> 0 Then WindowHandle = gdk_x11_surface_get_xid(WindowHandle)
End Function

' The place of a window on the screen with its frame, in pixels: left, top, right, bottom. False: not known yet, as the window manager has not
' had its turn; then the place that it was given counts.
Public Function WindowPlace(ByVal Handle As LongLong, R() As Long) As Boolean
    Dim b(0 To 3) As LongLong
    b(0) = Handle
    GtkRun AddressOf FindsPlace, VarPtr(b(0))
    If b(1) = 0 Then Exit Function
    MemCopy VarPtr(R(0)), VarPtr(b(2)), 16
    WindowPlace = True
End Function

Private Function FindsPlace(ByVal B As LongPtr) As Long
    Dim i As Long, r(0 To 3) As Long
    For i = 0 To 15
        If mMoved(i) = MemLongLong(B) Then If SysMilliseconds() - mMovedAt(i) < SETTLES Then Exit Function Else mMoved(i) = 0
    Next
    If Not PlaceNow(MemLongLong(B), r) Then Exit Function
    MemCopy B + 16, VarPtr(r(0)), 16
    MemLongLong(B + 8) = 1
End Function

' Every event of X before GDK's own handlers have it (the signal xevent of GDK's display).
Private Function OnX(ByVal Hint As LongPtr, ByVal Count As Long, ByVal Values As LongPtr, ByVal Data As LongPtr) As Long
    Dim e As LongLong, r(0 To 3) As Long, i As Long
    OnX = 1
    e = MemLongLong(Values + 32)                                     ' (two values of 24 bytes, each with its type first)
    Select Case MemLong(e)
    Case mFixes                                                      ' (the same as SelectionClear below, in another way)
        If mFixes <> 0 And MemLongLong(e + 56) = 1 And MemLongLong(e + 48) <> MemLongLong(e + 32) Then If XGetSelectionOwner(GdkDpy, 1) = MemLongLong(e + 32) Then MemLongLong(e + 56) = 0
    Case 22                                                          ' ConfigureNotify: it is where it was to go, and what comes from now on is true
        For i = 0 To 15
            If mMoved(i) <> 0 And mMoved(i) = MemLongLong(e + 40) Then If PlaceNow(mMoved(i), r) Then If r(0) = mMovedX(i) And r(1) = mMovedY(i) Then mMoved(i) = 0
        Next
    Case 29                                                          ' SelectionClear
        ' A selected text is X's PRIMARY too. Where one was given up and the next one taken at the same time of X (a key, and the program selects in its event), GDK hears
        ' of the first when it has the second, and takes the selection away. Then X still names the window as the owner: GDK is not to take it for PRIMARY (1).
        If MemLongLong(e + 40) = 1 Then If XGetSelectionOwner(GdkDpy, 1) = MemLongLong(e + 32) Then MemLongLong(e + 40) = 0
    End Select
End Function

' On GTK's thread.
Private Function PlaceNow(ByVal Handle As LongLong, R() As Long) As Boolean
    Dim f(0 To 3) As Long, x As Long, y As Long, w As Long, h As Long, k As LongLong, n As Long, d As Long
    If Not ReadFrame(Handle, f) Then Exit Function
    If XGetGeometry(GdkDpy, Handle, VarPtr(k), VarPtr(x), VarPtr(y), VarPtr(w), VarPtr(h), VarPtr(n), VarPtr(d)) = 0 Then Exit Function
    If XTranslateCoordinates(GdkDpy, Handle, k, 0, 0, VarPtr(x), VarPtr(y), VarPtr(k)) = 0 Then Exit Function
    R(0) = x - f(0): R(1) = y - f(1): R(2) = x + w + f(2): R(3) = y + h + f(3)
    PlaceNow = True
End Function

Public Sub WindowFrame(ByVal Handle As LongLong, F() As Long)
    Dim now_(0 To 3) As Long, i As Long
    If Not ReadFrame(Handle, now_) Then Exit Sub
    For i = 0 To 3: F(i) = now_(i): Next
End Sub

Public Sub PutIcons(ByVal Window As LongLong, ByVal Handle As LongLong, ByVal Icon As StdPicture, Mine() As LongLong)
    PutIcon Window, Icon
End Sub

Public Sub DropIcons(Mine() As LongLong)
End Sub

Public Sub PutPlace(ByVal Handle As LongLong, ByVal X As Long, ByVal Y As Long)
    Dim b(0 To 2) As LongLong
    b(0) = Handle: b(1) = X: b(2) = Y
    GtkRun AddressOf PutsThere, VarPtr(b(0))
End Sub

Private Function PutsThere(ByVal B As LongPtr) As Long
    Dim i As Long
    XMoveWindow GdkDpy, MemLongLong(B), MemLongLong(B + 8), MemLongLong(B + 16)
    XFlush GdkDpy
    For i = 0 To 15
        If mMoved(i) = MemLongLong(B) Then Exit For
    Next
    If i = 16 Then i = mMovedNext: mMovedNext = (i + 1) And 15
    mMoved(i) = MemLongLong(B)
    mMovedX(i) = MemLongLong(B + 8): mMovedY(i) = MemLongLong(B + 16)
    mMovedAt(i) = SysMilliseconds()
End Function

' (X has one focus for all threads.)
Public Sub ComesFront(ByVal Handle As LongLong)
End Sub

' A window was shown: returns when the window manager has put it on the screen, or in a second when nobody does.
Public Sub WaitShown(ByVal Handle As LongLong)
    Dim a(0 To 16) As LongLong, ends As LongLong
    ends = SysMilliseconds() + 1000
    Do
        If XGetWindowAttributes(GdkDpy, Handle, VarPtr(a(0))) = 0 Then Exit Sub
        If MemLong(VarPtr(a(0)) + 92) = 2 Then Exit Do                        ' (its map_state: IsViewable)
        If SysMilliseconds() >= ends Then Exit Sub
        Rest 1
    Loop
    GtkSettle
End Sub

' The window that only the IDE's designer needs (GtkStage.cls): the window manager does not see it, so it stays out of sight, and never becomes the active one.
Public Sub HideStage(ByVal Window As LongLong)
    Dim a(0 To 13) As LongLong                                       ' XSetWindowAttributes: override_redirect at 88
    gdk_x11_surface_set_frame_sync_enabled gtk_native_get_surface(Window), 0        ' (nobody tells GDK when it was drawn)
    MemLong(VarPtr(a(11))) = 1
    XChangeWindowAttributes GdkDpy, WindowHandle(Window), 512, VarPtr(a(0))
    XMoveWindow GdkDpy, WindowHandle(Window), -20000, -20000
    XFlush GdkDpy
End Sub

' (GTK does it.)
Public Sub PutExtent(ByVal Handle As LongLong, ByVal Wide As Long, ByVal High As Long)
End Sub

' The buttons of its title: bits 1 ControlBox, 2 minimize, 4 maximize (_MOTIF_WM_HINTS: which of them there are, functions, decorations).
Public Sub PutBoxes(ByVal Handle As LongLong, ByVal Boxes As Long, ByVal InBar As Boolean)
    Dim h(0 To 4) As LongLong, a As LongLong
    h(0) = 3
    h(1) = 2 Or 4: h(2) = 2 Or 4 Or 8                                ' resize and move; border, handles, title
    If (Boxes And 1) <> 0 Then h(1) = h(1) Or 32: h(2) = h(2) Or 16
    If (Boxes And 3) = 3 Then h(1) = h(1) Or 8: h(2) = h(2) Or 32
    If (Boxes And 5) = 5 Then h(1) = h(1) Or 16: h(2) = h(2) Or 64
    a = AtomOf("_MOTIF_WM_HINTS")
    XChangeProperty GdkDpy, Handle, a, a, 32, 0, VarPtr(h(0)), 5
End Sub

' It has no button in the task bar.
Public Sub PutBar(ByVal Window As LongLong, ByVal InBar As Boolean)
    gdk_x11_surface_set_skip_taskbar_hint gtk_native_get_surface(Window), IIf(InBar, 0, 1)
    gdk_x11_surface_set_skip_pager_hint gtk_native_get_surface(Window), IIf(InBar, 0, 1)
End Sub

' The box or modal form that is shown next belongs to this window of GTK's.
Public Sub BoxOver(ByVal Handle As LongLong)
    OwnerThere = Handle
End Sub

' A window does not take part while another one is answered. (GtkForm keeps the keys and the mouse from its controls; X has nothing for the window.)
Public Sub HoldWindow(ByVal Handle As LongLong, ByVal Held As Boolean)
End Sub

' ---- OLE drag and drop (GtkOle.bas)

' GDK's own is not to be asked about this window.
Public Sub NoDrops(ByVal Handle As LongLong)
    XDeleteProperty GdkDpy, Handle, AtomOf("XdndAware")
End Sub

' The mouse button that is held: MK_..., or 0.
Public Function HeldButton() As Long
    Dim r As LongLong, c As LongLong, x As Long, y As Long, a As Long, b As Long, s As Long
    XQueryPointer GdkDpy, XDefaultRootWindow(GdkDpy), VarPtr(r), VarPtr(c), VarPtr(x), VarPtr(y), VarPtr(a), VarPtr(b), VarPtr(s)
    If (s And 256) <> 0 Then HeldButton = 1 Else If (s And 1024) <> 0 Then HeldButton = 2 Else If (s And 512) <> 0 Then HeldButton = 16
End Function

' (GDK had the mouse all the time: it knows.)
Public Function ButtonLost(ByVal Handle As LongLong, ByVal Button As Long) As Long
End Function

' The window of GTK at a place of the screen, in pixels: it stands in the one that the window manager made for it.
Public Function TopWindowAt(ByVal X As Long, ByVal Y As Long) As LongLong
    Dim w As LongLong, root As LongLong, child As LongLong, a As Long, b As Long
    If GtkOffered <> 0 Then TopWindowAt = GtkOffered: Exit Function
    root = XDefaultRootWindow(GdkDpy)
    w = root
    Do
        If XTranslateCoordinates(GdkDpy, root, w, X + OriginX, Y + OriginY, VarPtr(a), VarPtr(b), VarPtr(child)) = 0 Or child = 0 Then Exit Function
        w = child
        If Not GtkFormOfWindow(w) Is Nothing Then TopWindowAt = w: Exit Function
    Loop
End Function

' A place of the screen becomes one in the window.
Public Sub ToClient(ByVal Handle As LongLong, ByRef X As Long, ByRef Y As Long)
    Dim child As LongLong, a As Long, b As Long
    If XTranslateCoordinates(GdkDpy, XDefaultRootWindow(GdkDpy), Handle, X + OriginX, Y + OriginY, VarPtr(a), VarPtr(b), VarPtr(child)) <> 0 Then X = a: Y = b
End Sub

' ---------------------------------------------------------------- who wakes whom

' On GTK's thread, before anybody calls it.
Public Sub ServeStart()
    Dim k(0 To 1) As Long
    mDpy = gdk_x11_display_get_xdisplay(gdk_display_get_default())
    If XQueryExtension(GdkDpy, U("XFIXES"), VarPtr(k(0)), VarPtr(mFixes), VarPtr(k(1))) = 0 Then mFixes = 0
    g_signal_add_emission_hook g_signal_lookup(U("xevent"), MemLongLong(MemLongLong(gdk_display_get_default()))), 0, AddressOf OnX, 0, 0
End Sub

' A call waits for GTK's thread.
' (the library's own loop of the drag looks at GtkEscaped)
Public Sub EscapeDrag()
End Sub

Public Sub RingGtk()
    Dim id As Long
    id = RingIdle(-100, AddressOf OnRing, 0, 0)
End Sub

' On it: more of them wait, but GTK draws first.
Public Sub RingLater()
    Dim id As Long
    id = RingIdle(121, AddressOf OnRing, 0, 0)                       ' (GDK draws with 120)
End Sub

Private Function OnRing(ByVal Data As LongPtr) As Long
    GtkServe
End Function

' Waits until the number at Done is 1, and makes it 2 meanwhile.
Public Sub Sleeps(ByVal Done As LongLong, ByVal Bell As LongLong)
    If AtomicCompareExchange(MemLong(Done), 2, 0) <> 0 Then Exit Sub
    Do While AtomicAdd(MemLong(Done), 0) = 2
        SysWaitWhile Done, 2, -1
    Loop
End Sub

Public Sub Wakes(ByVal Done As LongLong, ByVal Bell As LongLong)
    SysWakeAll Done
End Sub
