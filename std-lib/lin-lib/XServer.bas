Attribute VB_Name = "XServer"
' The connection to the X server and what is asked of it and of the window manager: windows, their hints, frames, states and pictures.
Option Explicit

Private Declare Function CPoll Lib "libc.so.6" Alias "poll" (ByVal Fds As LongPtr, ByVal Count As LongPtr, ByVal Timeout As Long) As Long
Private Declare Function setlocale Lib "libc.so.6" (ByVal Category As Long, ByVal Locale As LongPtr) As LongPtr
Private Declare Function getpid Lib "libc.so.6" () As Long

Public PerThread Dpy As LongLong            ' the connection, 0 before the first window
Public PerThread RootWnd As LongLong
Public PerThread ScreenDots As Long         ' dots per inch
Public PerThread Im As LongLong             ' the input method
Public PerThread LastTime As LongLong       ' the X time of the last key, button or move
Public PerThread FocusAsked As LongLong     ' when the focus was asked for last
Private PerThread mClockWnd As LongLong     ' a window that nobody sees: its changes tell the server's time
Private mOldFailed As LongLong    ' of a component: the function for errors that the process had before
Private PerThread mScreen As Long
Private PerThread mVisual As LongLong
Private PerThread mColors As LongLong
Private PerThread mDepth As Long
Private PerThread mDefault As Boolean       ' the screen's own visual is used
Private PerThread mManager As Boolean       ' a window manager runs that tells the sizes of its frames
Private PerThread mFrames(0 To 15, 0 To 3) As Long
Private PerThread mKnown(0 To 15) As Boolean
Private PerThread mPointers() As LongLong   ' cursors made so far: number, X's cursor
Private PerThread mPointerCount As Long
Private PerThread mFlushAt As LongLong
Private mDrawer As Long           ' the thread that has mDrawLock, and how often
Private mDrawDeep As Long
Private mDrawLock As LongLong
Private mStartLock As LongLong    ' one thread at a time connects
Private PerThread mEnd As XEnd     ' closes the connection when the thread ends
Private mTops() As WinData        ' the top windows, for the thread that shows drawing (under mDrawLock)
Private mTopCount As Long
Private mShower As LongLong       ' that thread
Private mAwake As Long            ' 1: it has something to do

Public Enum AtomIds
    WmProtocols
    WmDelete
    WmState
    NetPing
    NetName
    NetIcon
    NetKind
    NetKindNormal
    NetKindDialog
    NetKindUtility
    NetKindPopup
    NetState
    NetHidden
    NetWide
    NetHigh
    NetAbove
    NetSkip
    NetSkipPager
    NetActive
    NetFrame
    NetAskFrame
    NetArea
    NetSupported
    NetCheck
    MotifHints
    Utf8Text
    NetUserTime
    NetPid
    NetGlass
    UbeData
    LastAtom
End Enum
Private PerThread mAtoms(0 To LastAtom) As LongLong

Public Property Get Atom(ByVal Which As AtomIds) As LongLong
    Dim s As String, b As LongLong, n As LongLong
    If mAtoms(Which) = 0 Then
        s = Choose(Which + 1, "WM_PROTOCOLS", "WM_DELETE_WINDOW", "WM_STATE", "_NET_WM_PING", "_NET_WM_NAME", "_NET_WM_ICON", "_NET_WM_WINDOW_TYPE", _
            "_NET_WM_WINDOW_TYPE_NORMAL", "_NET_WM_WINDOW_TYPE_DIALOG", "_NET_WM_WINDOW_TYPE_UTILITY", "_NET_WM_WINDOW_TYPE_POPUP_MENU", _
            "_NET_WM_STATE", "_NET_WM_STATE_HIDDEN", "_NET_WM_STATE_MAXIMIZED_HORZ", "_NET_WM_STATE_MAXIMIZED_VERT", "_NET_WM_STATE_ABOVE", _
            "_NET_WM_STATE_SKIP_TASKBAR", "_NET_WM_STATE_SKIP_PAGER", "_NET_ACTIVE_WINDOW", "_NET_FRAME_EXTENTS", "_NET_REQUEST_FRAME_EXTENTS", _
            "_NET_WORKAREA", "_NET_SUPPORTED", "_NET_SUPPORTING_WM_CHECK", "_MOTIF_WM_HINTS", "UTF8_STRING", "_NET_WM_USER_TIME", "_NET_WM_PID", _
            "_NET_WM_WINDOW_OPACITY", "_UBE_DATA")
        b = Utf8Of(s, n)
        mAtoms(Which) = XLib.XInternAtom(Dpy, b, 0)
        MemFree b
    End If
    Atom = mAtoms(Which)
End Property

' ---------------------------------------------------------------- the connection

' Error 5 when there is no X server that the program may use.
Public Sub XStart()
    Dim s As String
    s = Started()
    If s <> "" Then Err.Raise 5, , s
End Sub

' The same without an error: False when there is none. (A program can print then, with a screen of 96 dots in an inch.)
Public Function XTry() As Boolean
    XTry = (Started() = "")
End Function

' Gives why there is no connection.
Private Function Started() As String
    If Dpy <> 0 Then Exit Function
    If ProjectCarried Then Started = Connect(): Exit Function
    On Error GoTo Failed
    SysLockEnter mStartLock
#If LockCheck Then
    LockOver                        ' (no leaf: connecting takes other locks and makes objects. Nobody who has another lock asks for this one)
#End If
    If Dpy = 0 Then Started = Connect()
    SysLockLeave mStartLock
    Exit Function
Failed:
    SysLockLeave mStartLock
    Err.Raise Err.Number, , Err.Description
End Function

Private Function Connect() As String
    Dim info(0 To 7) As LongLong, d As LongLong, b As LongLong, n As LongLong, p As LongLong, v() As LongLong
    Gdi.GdiStockFont = AddressOf FontInto
    If ProjectCarried Then
        b = Utf8Of("", n)
        XLib.XReady b
    Else
        XLib.XInitThreads
        b = Utf8Of("", n)
        setlocale 0, b                    ' (LC_CTYPE: the input method needs the language)
    End If
    If ProjectCarried Then d = XLib.XOpened() Else d = XLib.XOpenDisplay(0)
    If d = 0 Then MemFree b: Connect = "No connection to the X server (DISPLAY)": Exit Function
    Dpy = d
    d = XLib.XSetErrorHandler(AddressOf XFailed)
    If ServeInstance <> 0 And d <> 0 And mOldFailed = 0 Then mOldFailed = d
    d = Dpy
    mScreen = XLib.XDefaultScreen(d)
    RootWnd = XLib.XRootWindow(d, mScreen)
    If XLib.XMatchVisualInfo(d, mScreen, 24, 4, VarPtr(info(0))) = 0 Then       ' 24 bits, TrueColor
        MemFree b
        Connect = "The X server has no screen with 24-bit colors"
        Exit Function
    End If
    mVisual = info(0): mDepth = 24
    mColors = XLib.XCreateColormap(d, RootWnd, mVisual, 0)
    XLib.XSelectInput d, RootWnd, &H20000                                       ' StructureNotifyMask: its size
    If [@Handled]("Form", "DpiChanged") Then XLib.XSelectInput d, RootWnd, &H420000       ' and PropertyChangeMask
    If ProjectCarried Then
        ImOpen d, b
    Else
        XLib.XSetLocaleModifiers b
        Im = XLib.XOpenIM(d, 0, 0, 0)
    End If
    MemFree b
    XLib.XkbSetDetectableAutoRepeat d, 1, 0
    ScreenDots = ReadDpi()
    ReadScreens True
    If ReadLongs(RootWnd, Atom(NetCheck), v) > 0 Then
        If ReadLongs(RootWnd, Atom(NetSupported), v) > 0 Then
            For p = 0 To UBound(v)
                If v(p) = Atom(NetAskFrame) Then mManager = True
            Next
        End If
    End If
    StartWindows
    StartEvents
    Set mEnd = New XEnd
    mEnd.Dpy = d: mEnd.Im = Im: mEnd.WakeFd = WakeFd()
    If ProjectConsole = 0 Then ErrorBox = AddressOf Boxes.ShowErrorBox      ' (an error that ends the program is shown)
End Function

Private Sub ImOpen(ByVal D As LongLong, ByVal Modifiers As LongLong)
    XLib.XTurn True
    XLib.XSetLocaleModifiers Modifiers
    Im = XLib.XOpenIM(D, 0, 0, 0)
    XLib.XTurn False
End Sub

' Closes this too when the thread ends.
Public Sub EndsWith(ByVal Fd As Long)
    mEnd.TouchFd = Fd + 1
End Sub

Public Sub EndsWithDots(ByVal Fd As Long)
    mEnd.DotsFd = Fd + 1
End Sub

Private Function FontInto(ByVal Block As LongPtr, ByVal Number As LongPtr, ByVal Font As LongPtr) As Long
    MemLongLong(Font) = GdiFonts.StockFont(Number)
End Function

' X tells of a request that failed: nearly always a window that another program closed meanwhile.
Public Function XFailed(ByVal D As LongPtr, ByVal Ev As LongPtr) As Long
    ' (X has one such function for the whole process: a component gives others what is theirs)
    If mOldFailed <> 0 And D <> Dpy Then XFailed = ComCall(mOldFailed, -1, D, Ev)
End Function

' Xft.dpi of the user's settings, 96 when there is none.
Private Function ReadDpi() As Long
    Dim a As LongLong, b As LongLong, n As LongLong, p As LongLong
    a = Utf8Of("Xft", n): b = Utf8Of("dpi", n)
    p = XLib.XGetDefault(Dpy, a, b)
    If p <> 0 Then ReadDpi = Val(Utf16Of(p))
    MemFree a: MemFree b
    If ReadDpi < 48 Or ReadDpi > 960 Then ReadDpi = 96
End Function

' The same as it is now: XGetDefault keeps what was there at the start. 0: it is not set.
Public Function DpiNow() As Long
    Dim kind As LongLong, form As Long, n As LongLong, after As LongLong, data As LongLong, s As String, i As Long
    If XLib.XGetWindowProperty(Dpy, RootWnd, 23, 0, 65536, 0, 0, kind, form, n, after, data) <> 0 Then Exit Function
    If data = 0 Then Exit Function
    s = vbLf & Utf16Of(data)                                                    ' (X puts a zero after it)
    XLib.XFree data
    i = InStr(s, vbLf & "Xft.dpi:")
    If i > 0 Then DpiNow = Val(Replace(Mid$(s, i + 9, 20), vbTab, " "))
End Function

Public Function ScreenNumber() As Long
    ScreenNumber = mScreen
End Function

' A property made of whole numbers; gives how many.
Public Function ReadLongs(ByVal Window As LongLong, ByVal Prop As LongLong, V() As LongLong) As Long
    Dim kind As LongLong, form As Long, n As LongLong, after As LongLong, data As LongLong, i As Long
    If XLib.XGetWindowProperty(Dpy, Window, Prop, 0, 4096, 0, 0, kind, form, n, after, data) <> 0 Then Exit Function
    If form = 32 And n > 0 Then
        ReDim V(0 To n - 1)
        MemCopy VarPtr(V(0)), data, n * 8
        ReadLongs = n
    End If
    If data <> 0 Then XLib.XFree data
End Function

Private Sub WriteLongs(ByVal Window As LongLong, ByVal Prop As LongLong, ByVal Kind As LongLong, V() As LongLong, ByVal Count As Long)
    XLib.XChangeProperty Dpy, Window, Prop, Kind, 32, 0, VarPtr(V(0)), Count
End Sub

' ---------------------------------------------------------------- windows

Public Function XMake(ByVal w As WinData) As LongLong
    Dim a(0 To 13) As LongLong, p As WinData, mask As LongLong, x As Long, y As Long, over As LongLong
    ' XSetWindowAttributes: bit_gravity 4*8, event_mask 9*8, override_redirect 11*8, colormap 12*8
    If w.IsTop Then
        over = RootWnd: x = w.X: y = w.Y
        a(4) = 1                                                                 ' NorthWestGravity: the pixels stay when it grows
        a(9) = &H62807F                                                          ' keys, buttons, moves, enter, leave, expose, structure, focus, property
        a(11) = IIf(w.Managed, 0, 1)
        a(12) = mColors
        mask = 8 Or 16 Or 512 Or 2048 Or 8192                                    ' border pixel, bit gravity, override, events, colormap
    Else
        Set p = WinOf(w.Parent)
        over = p.Handle
        x = w.X + p.InLeft - p.OutLeft: y = w.Y + p.InTop - p.OutTop
        a(4) = 1: a(9) = &H8000&: a(12) = mColors                                ' expose
        mask = 8 Or 16 Or 2048 Or 8192
    End If
    w.AtX = x: w.AtY = y: w.AtW = IIf(w.W < 1, 1, w.W): w.AtH = IIf(w.H < 1, 1, w.H)
    If w.IsTop Then x = x + OriginX: y = y + OriginY
    XMake = XLib.XCreateWindow(Dpy, over, x, y, w.AtW, w.AtH, 0, mDepth, 1, mVisual, mask, VarPtr(a(0)))
    If w.IsTop Then w.Dpy = Dpy: w.Visual = mVisual: TopsAdd w
End Function

' The window is destroyed; what is in it is gone already.
Public Sub XClose(ByVal w As WinData)
    If w.Input <> 0 Then XLib.XDestroyIC w.Input: w.Input = 0
    If w.IsTop Then
        DrawLock
        DropSheet w
        TopsDrop w
        DrawUnlock
        If w.Gc <> 0 Then XLib.XFreeGC Dpy, w.Gc: w.Gc = 0
    End If
    XLib.XDestroyWindow Dpy, w.Handle
End Sub

' W, which was a child, is going to be in a window of another module (Embeds), with a sheet of its own; or it comes back from there.
Public Sub XGuest(ByVal w As WinData, ByVal IsIn As Boolean)
    If IsIn Then
        w.IsTop = True: w.Managed = False
        w.Dpy = Dpy: w.Visual = mVisual
        ' (all of a popup's events but keys and focus: the keys go on to the top window)
        XLib.XSelectInput Dpy, w.Handle, &H42807C
        TopsAdd w
    Else
        XLib.XSelectInput Dpy, w.Handle, &H8000&
        DrawLock
        DropSheet w
        TopsDrop w
        DrawUnlock
        If w.Gc <> 0 Then XLib.XFreeGC Dpy, w.Gc: w.Gc = 0
        w.SheetW = 0: w.SheetH = 0
        Set w.Todo = Nothing
        w.IsTop = False
    End If
End Sub

' X's window gets the place, size, order and visibility that w has now. Flags: SetWindowPos's, for what changed.
Public Sub XPlace(ByVal w As WinData, ByVal Flags As Long, ByVal IsState As Boolean)
    Dim c(0 To 4) As LongLong, p As WinData, x As Long, y As Long, ww As Long, hh As Long, mask As Long, shows As Boolean, before As LongLong, at As LongLong
    at = VarPtr(c(0))
    ww = w.W - w.OutLeft - w.OutRight: hh = w.H - w.OutTop - w.OutBottom
    If w.IsTop Then
        x = w.X: y = w.Y
        shows = w.IsShown And Not w.Cloaked
        If (w.Style And &H20000000) <> 0 Then x = w.AtX: y = w.AtY: ww = w.AtW: hh = w.AtH
        If w.Managed And w.AtMapped And (w.Style And &H1000000) <> 0 And IsState Then x = w.AtX: y = w.AtY: ww = w.AtW: hh = w.AtH    ' (the window manager does it)
    Else
        Set p = WinOf(w.Parent)
        x = w.X + p.InLeft - p.OutLeft: y = w.Y + p.InTop - p.OutTop
        shows = w.IsShown And ww > 0 And hh > 0
    End If
    If ww < 1 Then ww = 1
    If hh < 1 Then hh = 1
    If x <> w.AtX Then mask = 1
    If y <> w.AtY Then mask = mask Or 2
    If ww <> w.AtW Then mask = mask Or 4
    If hh <> w.AtH Then mask = mask Or 8
    If w.IsTop And w.Managed Then
        If mask <> 0 Then
            Hints w, ww, hh
            If w.AtMapped Then w.AskedAt = SysMilliseconds()
        End If
        If (mask And 3) <> 0 Then mask = mask Or 3
    End If
    w.AtX = x: w.AtY = y: w.AtW = ww: w.AtH = hh
    If w.IsTop And w.Host = 0 Then x = x + OriginX: y = y + OriginY
    MemLong(at) = x: MemLong(at + 4) = y: MemLong(at + 8) = ww: MemLong(at + 12) = hh
    If (Flags And 4) = 0 Then
        If Not w.IsTop Then
            before = BeforeIt(w)
            If before <> 0 Then mask = mask Or 96: c(3) = before: MemLong(at + 32) = 1 Else mask = mask Or 64       ' below that one, or in front
        ElseIf Not w.Managed Then
            mask = mask Or 64
        ElseIf w.AtMapped Then
            If w.NextKid Is Nothing Then XLib.XLowerWindow Dpy, w.Handle Else If BeforeIt(w) = 0 Then XLib.XRaiseWindow Dpy, w.Handle
        End If
    End If
    If mask <> 0 Then XLib.XConfigureWindow Dpy, w.Handle, mask, at
    If shows <> w.AtMapped Then
        If shows Then
            If w.IsTop And w.Host = 0 Then AllHints w, (Flags And 16) <> 0
            w.IsMapped = True
            XLib.XMapWindow Dpy, w.Handle
        Else
            w.IsMapped = False
            If w.IsTop And w.Managed Then XLib.XWithdrawWindow Dpy, w.Handle, mScreen Else XLib.XUnmapWindow Dpy, w.Handle
        End If
        w.AtMapped = shows
        If w.IsTop Then w.AskedAt = SysMilliseconds()
    End If
End Sub

' ---------------------------------------------------------------- what the window manager is told

Private Function TakesData() As Boolean
    If [@Handled]("Form", "DataReceived") Then TakesData = True
End Function

' All that it wants to know before a window is shown.
' Does the program have events of fingers and pens? Then the server is asked for them.
Private Sub AskFingers(ByVal w As WinData)
    If [@Handled]("Visual", "TouchDown") Then
        WatchFingers w
    ElseIf [@Handled]("Visual", "TouchMove") Then
        WatchFingers w
    ElseIf [@Handled]("Visual", "TouchUp") Then
        WatchFingers w
    ElseIf [@Handled]("Visual", "TouchCancel") Then
        WatchFingers w
    ElseIf [@Handled]("Visual", "Zoom") Then
        WatchFingers w
    ElseIf [@Handled]("Visual", "Rotate") Then
        WatchFingers w
    End If
End Sub

Private Sub AllHints(ByVal w As WinData, ByVal Quiet As Boolean)
    Dim h(0 To 6) As LongLong, a(0 To 3) As LongLong, n As LongLong, b As LongLong, c As LongLong, o As WinData
    If w.Input = 0 And Im <> 0 And w.Managed Then
        w.Input = NewInput(w.Handle)
    End If
    If Not w.Managed Then
        WriteKind w.Handle, NetKindPopup
        Exit Sub
    End If
    XTitle w
    Styles w
    AskFingers w
    Hints w, w.AtW, w.AtH
    b = Utf8Of(AppTitle(), n)
    h(0) = b: h(1) = b
    XLib.XSetClassHint Dpy, w.Handle, VarPtr(h(0))
    MemFree b
    h(0) = 3: MemLong(VarPtr(h(1))) = 1                                         ' XWMHints: InputHint, StateHint
    MemLong(VarPtr(h(1)) + 4) = IIf((w.Style And &H20000000) <> 0, 3, 1)
    XLib.XSetWMHints Dpy, w.Handle, VarPtr(h(0))
    a(0) = getpid()
    WriteLongs w.Handle, Atom(NetPid), 6, a, 1                                   ' XA_CARDINAL (AppActivate)
    a(0) = Atom(WmDelete): a(1) = Atom(NetPing)
    a(2) = Atom(UbeData)                                                         ' (the sender sees that this program takes data)
    XLib.XSetWMProtocols Dpy, w.Handle, VarPtr(a(0)), IIf(TakesData(), 3, 2)
    Set o = WinOf(w.Owner)
    If Not o Is Nothing Then
        If o.Host <> 0 Then
            If AskOwner(AskTop, o.Host, 0, 0, 0, n) Then XLib.XSetTransientForHint Dpy, w.Handle, n
        ElseIf o.AtMapped Then
            XLib.XSetTransientForHint Dpy, w.Handle, o.Handle
        End If
    ElseIf OwnerThere <> 0 Then
        ' over the window of the program that called this component
        XLib.XSetTransientForHint Dpy, w.Handle, OwnerThere
        OwnerThere = 0
    End If
    WriteKind w.Handle, IIf(IsUtility(w.ExStyle), NetKindUtility, IIf((w.ExStyle And 1) <> 0, NetKindDialog, NetKindNormal))
    n = 0
    ReDim s(0 To 5) As LongLong
    If (w.Style And &H1000000) <> 0 Then s(0) = Atom(NetWide): s(1) = Atom(NetHigh): n = 2
    If (w.ExStyle And 8) <> 0 Then s(n) = Atom(NetAbove): n = n + 1
    If (w.ExStyle And &H40000) = 0 And w.Owner <> 0 Then s(n) = Atom(NetSkip): s(n + 1) = Atom(NetSkipPager): n = n + 2
    If n > 0 Then WriteLongs w.Handle, Atom(NetState), 4, s, n Else XLib.XDeleteProperty Dpy, w.Handle, Atom(NetState)
    XIcon w
    a(0) = ServerTime()
    If Quiet Then a(0) = 0
    WriteLongs w.Handle, Atom(NetUserTime), 6, a, 1
End Sub

Public Sub XTitle(ByVal w As WinData)
    Dim b As LongLong, n As LongLong
    If Not w.Managed Then Exit Sub
    b = Utf8Of(w.Text, n)
    XLib.XChangeProperty Dpy, w.Handle, Atom(NetName), Atom(Utf8Text), 8, 0, b, n
    XLib.XChangeProperty Dpy, w.Handle, 39, Atom(Utf8Text), 8, 0, b, n           ' WM_NAME
    MemFree b
End Sub

' What kind of window it is, for the window manager: one of the atoms NetKind...
Private Sub WriteKind(ByVal Window As LongLong, ByVal Kind As Long)
    Dim a(0 To 0) As LongLong
    a(0) = Atom(Kind)
    WriteLongs Window, Atom(NetKind), 4, a, 1
End Sub

' A tool window; one that is to have a button in the taskbar (WS_EX_APPWINDOW) is an ordinary window: window managers never give a utility window one.
Private Function IsUtility(ByVal ExStyle As LongLong) As Boolean
    IsUtility = (ExStyle And &H40080) = 128
End Function

' The buttons and borders that its styles mean.
Public Sub Styles(ByVal w As WinData)
    WriteMotif w.Handle, w.Style, w.ExStyle
End Sub

Private Sub WriteMotif(ByVal Window As LongLong, ByVal Style As LongLong, ByVal ExStyle As LongLong)
    Dim m(0 To 4) As LongLong, f As Long, d As Long
    m(0) = 3
    f = 4                                                                        ' move
    If (Style And &H40000) <> 0 Then f = f Or 2: d = d Or 4                       ' size
    If (Style And &H80000) <> 0 Then
        f = f Or 32: d = d Or 16                                                  ' close, menu
        If (Style And &H20000) <> 0 And (ExStyle And 128) = 0 Then f = f Or 8: d = d Or 32
        If (Style And &H10000) <> 0 And (ExStyle And 128) = 0 Then f = f Or 16: d = d Or 64
    End If
    If (Style And &HC00000) = &HC00000 Then
        d = d Or 10                                                               ' title, border
    ElseIf (Style And &H40000) <> 0 Then
        d = 6                                                                     ' border, size
    Else
        d = 0
    End If
    m(1) = f: m(2) = d
    WriteLongs Window, Atom(MotifHints), Atom(MotifHints), m, 5
End Sub

' Its size and place as wishes: Wide, High without the frame.
Private Sub Hints(ByVal w As WinData, ByVal Wide As Long, ByVal High As Long)
    Dim h(0 To 9) As LongLong, p As LongLong, m(0 To 4) As LongLong, q As LongLong
    p = VarPtr(h(0))
    h(0) = 8 Or 512                                                              ' PSize, PWinGravity
    If w.IsPlaced Or w.AtMapped Then h(0) = h(0) Or 5                              ' USPosition, PPosition
    If (w.Style And &H40000) = 0 And (w.Style And &H1000000) = 0 Then
        h(0) = h(0) Or 48                                                        ' the user may not change its size
        MemLong(p + 24) = Wide: MemLong(p + 28) = High: MemLong(p + 32) = Wide: MemLong(p + 36) = High
    ElseIf (w.Style And &H40000) <> 0 Then
        BigPlace w, m
        q = VarPtr(m(0))
        h(0) = h(0) Or 16
        MemLong(p + 24) = Positive(MemLong(q + 24) - w.OutLeft - w.OutRight): MemLong(p + 28) = Positive(MemLong(q + 28) - w.OutTop - w.OutBottom)
        If MemLong(q + 32) < Win32.GetSystemMetrics(59) Or MemLong(q + 36) < Win32.GetSystemMetrics(60) Then
            h(0) = h(0) Or 32
            MemLong(p + 32) = Positive(MemLong(q + 32) - w.OutLeft - w.OutRight): MemLong(p + 36) = Positive(MemLong(q + 36) - w.OutTop - w.OutBottom)
        End If
    End If
    MemLong(p + 8) = w.X + OriginX: MemLong(p + 12) = w.Y + OriginY: MemLong(p + 16) = Wide: MemLong(p + 20) = High
    MemLong(p + 72) = 1
    XLib.XSetWMNormalHints Dpy, w.Handle, p
End Sub

Private Function Positive(ByVal N As Long) As Long
    If N < 1 Then Positive = 1 Else Positive = N
End Function

' Minimized, maximized or neither, as its style says now.
Public Sub XState(ByVal w As WinData)
    If Not w.Managed Or Not w.AtMapped Then Exit Sub
    w.AskedAt = SysMilliseconds()
    If (w.Style And &H20000000) <> 0 Then
        XLib.XIconifyWindow Dpy, w.Handle, mScreen
    Else
        Hints w, w.AtW, w.AtH
        Tell w.Handle, NetState, IIf((w.Style And &H1000000) <> 0, 1, 0), Atom(NetWide), Atom(NetHigh), 1
        XLib.XMapWindow Dpy, w.Handle
    End If
End Sub

' A wish to the window manager.
Public Sub Tell(ByVal Window As LongLong, ByVal What As AtomIds, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal D As LongLong)
    Dim e(0 To 23) As LongLong
    MemLong(VarPtr(e(0))) = 33                                                   ' ClientMessage
    e(4) = Window: e(5) = Atom(What): MemLong(VarPtr(e(6))) = 32
    e(7) = A: e(8) = B: e(9) = C: e(10) = D
    XLib.XSendEvent Dpy, RootWnd, 0, &H180000, VarPtr(e(0))                      ' SubstructureNotify, SubstructureRedirect
End Sub

' Always in front, or no longer.
Public Sub XAbove(ByVal w As WinData)
    If w.Managed And w.AtMapped Then Tell w.Handle, NetState, IIf((w.ExStyle And 8) <> 0, 1, 0), Atom(NetAbove), 0, 1
End Sub

' How much of what is behind it shows through: Alpha 0 to 255.
Public Sub XGlass(ByVal w As WinData, ByVal Alpha As Long)
    Dim v(0 To 0) As LongLong
    v(0) = Alpha * 16843009^
    WriteLongs w.Handle, Atom(NetGlass), 6, v, 1                                 ' XA_CARDINAL
End Sub

' The X server's time now. The window manager refuses to activate a window for something older than its own last change of the focus.
Private Function ServerTime() As LongLong
    Dim a(0 To 13) As LongLong, e(0 To 23) As LongLong
    If mClockWnd = 0 Then
        a(9) = &H400000                                                          ' PropertyChangeMask
        mClockWnd = XLib.XCreateWindow(Dpy, RootWnd, -10, -10, 1, 1, 0, 0, 2, 0, 2048, VarPtr(a(0)))     ' InputOnly; CWEventMask
    End If
    XLib.XChangeProperty Dpy, mClockWnd, Atom(NetUserTime), 6, 32, 0, VarPtr(a(0)), 1
    XLib.XWindowEvent Dpy, mClockWnd, &H400000, VarPtr(e(0))
    ServerTime = e(6)
End Function

' The keys go to this top window now.
Public Sub XActivate(ByVal w As WinData)
    If Not w.AtMapped Or Not w.Managed Then Exit Sub
    FocusAsked = SysMilliseconds()
    If mManager Then Tell w.Handle, NetActive, 1, ServerTime(), 0, 0
    XLib.XSetInputFocus Dpy, w.Handle, 2, 0                                      ' RevertToParent, CurrentTime
End Sub

' Its icon as _NET_WM_ICON: width, height, then a color with its opacity for each dot.
Public Sub XIcon(ByVal w As WinData)
    Dim v() As LongLong, n As Long, h As LongLong, o As WinData
    If Not w.Managed Then Exit Sub
    h = w.IconBig
    If h = 0 Then h = w.Kind.Icon
    If h = 0 Then
        Set o = WinOf(w.Owner)
        If Not o Is Nothing Then h = o.IconBig
        If h = 0 Then h = Win32.LoadIconW(0, 32512)                              ' IDI_APPLICATION
    End If
    If h <> 0 Then AddIcon h, Win32.GetSystemMetrics(11), v, n
    If w.IconSmall <> 0 Then AddIcon w.IconSmall, Win32.GetSystemMetrics(49), v, n
    If n > 0 Then WriteLongs w.Handle, Atom(NetIcon), 6, v, n Else XLib.XDeleteProperty Dpy, w.Handle, Atom(NetIcon)
End Sub

Private Sub AddIcon(ByVal Icon As LongLong, ByVal Size As Long, V() As LongLong, ByRef N As Long)
    Dim c() As Long, i As Long
    IconDots Icon, Size, Size, c
    ReDim Preserve V(0 To N + Size * Size + 1)
    V(N) = Size: V(N + 1) = Size
    For i = 0 To Size * Size - 1
        V(N + 2 + i) = c(i) And &HFFFFFFFF^
    Next
    N = N + Size * Size + 2
End Sub

' The dots of an icon with their opacity in the high byte: drawn once on black and once on white.
Public Sub IconDots(ByVal Icon As LongLong, ByVal Wide As Long, ByVal High As Long, C() As Long)
    Dim h(0 To 9) As Long, dc As LongLong, bmp As LongLong, bits As LongLong, old As LongLong, i As Long, black As Long, white As Long, a As Long, n As Long
    Dim k As Long, part As Long
    n = Wide * High
    ReDim C(0 To n - 1)
    h(0) = 40: h(1) = Wide: h(2) = -High * 2: h(3) = &H200001
    bmp = Gdi.CreateDIBSection(0, VarPtr(h(0)), 0, VarPtr(bits), 0, 0)
    dc = Gdi.CreateCompatibleDC(0)
    old = Gdi.SelectObject(dc, bmp)
    For i = n To n * 2 - 1: MemLong(bits + i * 4&) = &HFFFFFF: Next
    Gdi.DrawIconEx dc, 0, 0, Icon, Wide, High, 0, 0, 3
    Gdi.DrawIconEx dc, 0, High, Icon, Wide, High, 0, 0, 3
    For i = 0 To n - 1
        black = MemLong(bits + i * 4&) And &HFFFFFF: white = MemLong(bits + (n + i) * 4&) And &HFFFFFF
        a = 255 - ((white And &HFF00&) \ 256 - (black And &HFF00&) \ 256)
        If a > 255 Then a = 255
        If a > 0 Then
            For k = 0 To 2
                part = (black \ 256& ^ k) And 255
                part = part * 255& \ a
                If part > 255 Then part = 255
                C(i) = C(i) Or part * 256& ^ k
            Next
            C(i) = C(i) Or IIf(a > 127, (a - 256) * &H1000000, a * &H1000000)
        End If
    Next
    Gdi.SelectObject dc, old
    Gdi.DeleteDC dc
    Gdi.DeleteObject bmp
End Sub

' ---------------------------------------------------------------- the window manager's frames

' How much it adds on each side to a window of these styles.
Public Sub FrameOf(ByVal Style As LongLong, ByVal ExStyle As LongLong, R() As Long)
    Dim i As Long, k As Long
    XStart
    If (Style And &HC00000) = &HC00000 Then k = 1
    If (Style And &H40000) <> 0 Then k = k Or 2
    If IsUtility(ExStyle) Then k = k Or 8
    If (k And 3) <> 0 And mManager And Not mKnown(k) Then AskFrame k, Style, ExStyle
    For i = 0 To 3: R(i) = mFrames(k, i): Next
End Sub

' A window that is never shown tells it.
Private Sub AskFrame(ByVal K As Long, ByVal Style As LongLong, ByVal ExStyle As LongLong)
    Dim h As LongLong, a(0 To 13) As LongLong, e(0 To 23) As LongLong, v() As LongLong, ends As LongLong, i As Long
    mKnown(K) = True
    a(9) = &H400000: a(12) = mColors
    h = XLib.XCreateWindow(Dpy, RootWnd, 0, 0, 200, 200, 0, mDepth, 1, mVisual, 8 Or 2048 Or 8192, VarPtr(a(0)))
    WriteMotif h, Style, ExStyle
    WriteKind h, IIf(IsUtility(ExStyle), NetKindUtility, NetKindNormal)
    Tell h, NetAskFrame, 0, 0, 0, 0
    ends = SysMilliseconds() + 300
    Do
        If ReadLongs(h, Atom(NetFrame), v) >= 4 Then
            mFrames(K, 0) = v(0): mFrames(K, 1) = v(2): mFrames(K, 2) = v(1): mFrames(K, 3) = v(3)
            Exit Do
        End If
        If SysMilliseconds() > ends Then Exit Do
        WaitForX 10
    Loop
    XLib.XDestroyWindow Dpy, h
End Sub

' The window manager says what its frame around w is: the client area keeps its size.
Public Sub NewFrame(ByVal w As WinData)
    Dim v() As LongLong, d(0 To 3) As Long, i As Long
    If Not w.Managed Then Exit Sub
    If ReadLongs(w.Handle, Atom(NetFrame), v) < 4 Then Exit Sub
    w.HasFrame = True
    d(0) = v(0) - w.OutLeft: d(1) = v(2) - w.OutTop: d(2) = v(1) - w.OutRight: d(3) = v(3) - w.OutBottom
    If d(0) = 0 And d(1) = 0 And d(2) = 0 And d(3) = 0 Then Exit Sub
    w.OutLeft = v(0): w.OutTop = v(2): w.OutRight = v(1): w.OutBottom = v(3)
    w.InLeft = w.InLeft + d(0): w.InTop = w.InTop + d(1): w.InRight = w.InRight + d(2): w.InBottom = w.InBottom + d(3)
    w.W = w.W + d(0) + d(2): w.H = w.H + d(1) + d(3)
    If w.AtMapped Then w.ToCheck = True: w.AskedAt = SysMilliseconds()
End Sub

' ---------------------------------------------------------------- the mouse

Public Sub XCapture(ByVal IsOn As Boolean)
    Dim w As WinData, rc As Long
    If IsOn Then
        Set w = TopOf(WinOf(CaptureWnd))
        If Not w.AtMapped Then
            Set w = Root.FirstKid                                                ' (Drags captures for a window that is never shown)
            Do Until w Is Nothing
                If w.AtMapped Then Exit Do
                Set w = w.NextKid
            Loop
            If w Is Nothing Then Exit Sub
        End If
        rc = XLib.XGrabPointer(Dpy, w.Handle, 0, &H4C, 1, 1, 0, 0, 0)            ' buttons, moves; asynchronous
    Else
        XLib.XUngrabPointer Dpy, 0
    End If
End Sub

' The cursor for one of Windows' numbers.
Public Function PointerNumbered(ByVal Number As Long) As LongLong
    Dim i As Long, s As Long
    XStart
    For i = 0 To mPointerCount - 1
        If mPointers(i * 2) = Number Then PointerNumbered = mPointers(i * 2 + 1): Exit Function
    Next
    Select Case Number
    Case 32513: s = 152                                                          ' text
    Case 32514: s = 150                                                          ' wait
    Case 32515: s = 34                                                           ' cross
    Case 32516: s = 114                                                          ' up
    Case 32642: s = 14                                                           ' sizes: northwest and southeast
    Case 32643: s = 12
    Case 32644: s = 108
    Case 32645: s = 116
    Case 32640, 32646: s = 52                                                    ' all directions
    Case 32648: s = 0                                                            ' no
    Case 32649: s = 60                                                           ' hand
    Case 32650: s = 150
    Case 32651: s = 92                                                           ' help
    Case Else: s = 68
    End Select
    PointerNumbered = KeepPointer(Number, XLib.XCreateFontCursor(Dpy, s))
End Function

Public Function KeepPointer(ByVal Number As LongLong, ByVal Pointer As LongLong) As LongLong
    If mPointerCount Mod 16 = 0 Then ReDim Preserve mPointers(0 To mPointerCount * 2 + 31)
    mPointers(mPointerCount * 2) = Number: mPointers(mPointerCount * 2 + 1) = Pointer
    mPointerCount = mPointerCount + 1
    KeepPointer = Pointer
End Function

' SetCursor's handle as X's cursor: one of these, or an icon, for which one is made.
Private Function PointerFor(ByVal Handle As LongLong) As LongLong
    Dim i As Long
    For i = 0 To mPointerCount - 1
        If mPointers(i * 2 + 1) = Handle Or mPointers(i * 2) = Handle Then PointerFor = mPointers(i * 2 + 1): Exit Function
    Next
    PointerFor = KeepPointer(Handle, PointerOf(Handle))
End Function

' An icon goes: another one may get its handle.
Public Sub DropPointer(ByVal Icon As LongLong)
    Dim i As Long
    For i = 0 To mPointerCount - 1
        If mPointers(i * 2) = Icon Then
            XLib.XFreeCursor Dpy, mPointers(i * 2 + 1)
            mPointerCount = mPointerCount - 1
            mPointers(i * 2) = mPointers(mPointerCount * 2): mPointers(i * 2 + 1) = mPointers(mPointerCount * 2 + 1)
            Exit Sub
        End If
    Next
End Sub

' In its own size and colours; with two colours when the server cannot do that.
Private Function PointerOf(ByVal Icon As LongLong) As LongLong
    Dim c() As Long, w As Long, h As Long, x As Long, y As Long, i As Long, light As Long, face() As Byte, mask() As Byte, line As Long, hx As Long, hy As Long
    Dim fore(0 To 1) As LongLong, back(0 To 1) As LongLong, a As LongLong, b As LongLong
    Gdi.IconMeasure Icon, w, h
    If w = 0 Or h = 0 Then Exit Function
    IconDots Icon, w, h, c
    Gdi.IconSpot Icon, 0, hx, hy
    PointerOf = DotsPointer(c, w, h, hx, hy)
    If PointerOf <> 0 Then Exit Function
    line = (w + 7) \ 8
    ReDim face(0 To line * h - 1): ReDim mask(0 To line * h - 1)
    For y = 0 To h - 1
        For x = 0 To w - 1
            i = c(y * w + x)
            If (i And &H80000000) <> 0 Then
                mask(y * line + x \ 8) = mask(y * line + x \ 8) Or 2 ^ (x And 7)
                light = (i And 255) * 11 + ((i \ 256) And 255) * 59 + ((i \ 65536) And 255) * 30
                If light < 12800 Then face(y * line + x \ 8) = face(y * line + x \ 8) Or 2 ^ (x And 7)
            End If
        Next
    Next
    MemInteger(VarPtr(back(0)) + 8) = -1: MemInteger(VarPtr(back(0)) + 10) = -1: MemInteger(VarPtr(back(0)) + 12) = -1       ' XColor: white
    a = XLib.XCreateBitmapFromData(Dpy, RootWnd, VarPtr(face(0)), w, h)
    b = XLib.XCreateBitmapFromData(Dpy, RootWnd, VarPtr(mask(0)), w, h)
    PointerOf = XLib.XCreatePixmapCursor(Dpy, a, b, VarPtr(fore(0)), VarPtr(back(0)), hx, hy)
    XLib.XFreePixmap Dpy, a: XLib.XFreePixmap Dpy, b
End Function

' SetCursor: the pointer for all of the top window that the mouse is over, or that has it.
Public Sub ShowPointerOn(ByVal w As WinData, ByVal Handle As LongLong)
    Dim p As LongLong
    If Handle <> 0 Then p = PointerFor(Handle)
    If w.Pointer = p Then Exit Sub
    w.Pointer = p
    XLib.XDefineCursor Dpy, w.Handle, p
    XLib.XFlush Dpy                                ' (seen also when the program is busy from now on)
End Sub

' ---------------------------------------------------------------- the pictures

' (The thread that has it may take it again.)
Public Sub DrawLock()
    If mDrawer <> SysThreadId() Then
        SysLockEnter mDrawLock
#If LockCheck Then
        LockOuter
#End If
        mDrawer = SysThreadId()
    End If
    mDrawDeep = mDrawDeep + 1
End Sub

Public Sub DrawUnlock()
    mDrawDeep = mDrawDeep - 1
    If mDrawDeep > 0 Then Exit Sub
    mDrawer = 0
    SysLockLeave mDrawLock
End Sub

' Gdi calls this at the first drawing after GdiTouched became 0. A program that is busy takes no messages, and its drawing must be seen all the
' same: a thread looks after it a moment later. When the messages were faster it finds nothing to do.
Private Function Touched(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    If mShower = 0 Then mShower = SysThreadCreate(AddressOf ShowBusy, 0)
    If AtomicExchange(mAwake, 1) = 0 Then SysWakeOne VarPtr(mAwake)
End Function

Private Function ShowBusy(ByVal Nothing_ As LongPtr) As LongPtr
    Dim i As Long, r(0 To 3) As Long
    Do
        SysWaitWhile VarPtr(mAwake), 0, -1
        CPoll 0, 0, 25
        AtomicExchange mAwake, 0
        If AtomicExchange(Gdi.GdiTouched, 0) <> 0 Then
            DrawLock
            For i = 0 To mTopCount - 1
                Dpy = mTops(i).Dpy: mVisual = mTops(i).Visual: mDepth = 24
                If mTops(i).AtMapped And mTops(i).Sheet <> 0 Then
                    If Gdi.GdiPeek(mTops(i).Sheet, r) Then PutFree mTops(i), r            ' (not forgotten: its own thread shows it once more)
                End If
                XLib.XFlush Dpy
            Next
            DrawUnlock
        End If
    Loop
End Function

Public Function HasTops() As Boolean
    HasTops = mTopCount > 0
End Function

' The top windows, as the other thread may see them.
Private Sub TopsAdd(ByVal w As WinData)
    DrawLock
    If mTopCount = 0 Then ReDim mTops(0 To 15): Gdi.GdiTouchProc = AddressOf Touched
    If mTopCount > UBound(mTops) Then ReDim Preserve mTops(0 To mTopCount * 2)
    Set mTops(mTopCount) = w
    mTopCount = mTopCount + 1
    DrawUnlock
End Sub

Private Sub TopsDrop(ByVal w As WinData)
    Dim i As Long
    For i = 0 To mTopCount - 1
        If mTops(i) Is w Then
            mTopCount = mTopCount - 1
            Set mTops(i) = mTops(mTopCount)
            Set mTops(mTopCount) = Nothing
            Exit For
        End If
    Next
End Sub

' A thread's connection is closed: its windows go with it.
Public Sub TopsGone(ByVal Connection As LongLong)
    Dim i As Long
    DrawLock
    For i = mTopCount - 1 To 0 Step -1
        If mTops(i).Dpy = Connection Then TopsDrop mTops(i)
    Next
    DrawUnlock
End Sub

' All that was drawn goes to the screen.
Public Sub ShowDrawn()
    Dim w As WinData, sent As Boolean
    If Root Is Nothing Then Exit Sub
    AtomicExchange Gdi.GdiTouched, 0
    DrawLock
    Set w = Root.FirstKid
    Do Until w Is Nothing
        If w.AtMapped And w.Sheet <> 0 Then
            DirtyInto w
            FindCovered w
            If Not w.Covered Is Nothing And Not w.Todo Is Nothing Then w.Todo.RemoveList w.Covered
            If w.Host <> 0 And Not w.Shape Is Nothing And Not w.Todo Is Nothing Then w.Todo.KeepList w.Shape
            If Not w.Todo Is Nothing Then If w.Todo.Count > 0 Then PutSheet w: sent = True
        End If
        Set w = w.NextKid
    Loop
    DrawUnlock
    If sent Then XLib.XFlush Dpy
End Sub

Private Sub PutSheet(ByVal w As WinData)
    Dim r(0 To 3) As Long, i As Long
    w.Todo.Keep 0, 0, w.AtW, w.AtH
    If w.Todo.Count > 20 And w.Covered Is Nothing And w.Shape Is Nothing Then
        w.Todo.Bounds r
        w.Todo.Clear
        w.Todo.Add r(0), r(1), r(2), r(3)
    End If
    For i = 0 To w.Todo.Count - 1
        w.Todo.Item i, r
        PutPart w, r
    Next
    w.Todo.Clear
End Sub

' R without what windows of other modules cover.
Private Sub PutFree(ByVal w As WinData, R() As Long)
    Dim a As RectList, i As Long, q(0 To 3) As Long
    If w.Covered Is Nothing And w.Shape Is Nothing Then PutPart w, R: Exit Sub
    Set a = New RectList
    a.Add R(0), R(1), R(2), R(3)
    If Not w.Covered Is Nothing Then a.RemoveList w.Covered
    If Not w.Shape Is Nothing Then a.KeepList w.Shape
    For i = 0 To a.Count - 1
        a.Item i, q
        PutPart w, q
    Next
End Sub

Private Sub PutPart(ByVal w As WinData, R() As Long)
    Dim g(0 To 15) As LongLong
    If w.Gc = 0 Then
        MemLong(VarPtr(g(0)) + 96) = 1                                            ' subwindow_mode: IncludeInferiors
        w.Gc = XLib.XCreateGC(Dpy, w.Handle, 32768, VarPtr(g(0)))
    End If
    If w.Image = 0 Then w.Image = XLib.XCreateImage(Dpy, mVisual, mDepth, 2, 0, w.Bits, w.SheetW, w.SheetH, 32, w.SheetW * 4)
    If R(2) > w.SheetW Then R(2) = w.SheetW
    If R(3) > w.SheetH Then R(3) = w.SheetH
    If R(0) < R(2) And R(1) < R(3) Then XLib.XPutImage Dpy, w.Handle, w.Gc, w.Image, R(0), R(1), R(0), R(1), R(2) - R(0), R(3) - R(1)
End Sub
