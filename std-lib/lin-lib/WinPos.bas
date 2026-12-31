Attribute VB_Name = "WinPos"
' The life of windows: made, moved, shown, activated, closed, with the messages that Windows sends and in its order.
Option Explicit

Public PerThread ActiveTop As LongLong      ' the active window
Public PerThread FocusWnd As LongLong       ' the window with the focus
Public PerThread CaptureWnd As LongLong     ' the window that gets all of the mouse
Private PerThread mKinds As Collection      ' the classes, by their names in small letters

' ---------------------------------------------------------------- classes

Public Sub AddKind(ByVal Name As String, ByVal Proc As LongLong, ByVal Style As Long, ByVal Pointer As LongLong, ByVal Brush As LongLong, _
    Optional ByVal Icon As LongLong)
    Dim k As WinKind
    If mKinds Is Nothing Then Set mKinds = New Collection
    If Not KindNamed(Name) Is Nothing Then Exit Sub
    Set k = New WinKind
    k.Name = Name: k.Proc = Proc: k.Style = Style: k.Pointer = Pointer: k.Brush = Brush: k.Icon = Icon
    mKinds.Put k
End Sub

Public Function KindNamed(ByVal Name As String) As WinKind
    Dim k As WinKind
    If mKinds Is Nothing Then Exit Function
    For Each k In mKinds
        If SameWord(k.Name, Name) Then Set KindNamed = k: Exit Function
    Next
End Function

' ---------------------------------------------------------------- making and closing

Public Function MakeWindow(ByVal ExStyle As Long, ByVal Class As String, ByVal Title As String, ByVal Style As Long, ByVal X As Long, ByVal Y As Long, _
    ByVal W As Long, ByVal H As Long, ByVal Parent As LongLong, ByVal Menu As LongLong, ByVal Instance As LongLong, ByVal Param As LongLong) As LongLong
    Dim n As WinData, k As WinKind, p As WinData, cs(0 To 9) As LongLong, r(0 To 3) As Long, sized As Boolean, name As String, a As RectList
    Set k = KindNamed(Class)
    If k Is Nothing Then Exit Function
    XStart
    Set n = New WinData
    Set n.Kind = k
    n.Proc = k.Proc
    n.Style = Style And Not &H10000000
    If (Style And &H40000000) = 0 And (Style And &H80000000) = 0 Then n.Style = n.Style Or &HC00000       ' WS_OVERLAPPED has a caption always
    n.Style = n.Style And &HFFFFFFFF^
    n.ExStyle = ExStyle And &HFFFFFFFF^
    SetEdge n
    n.Text = Title
    If (Style And &H40000000) <> 0 Then
        Set p = WinOf(Parent)
        If p Is Nothing Then Exit Function
        n.Parent = Parent
        n.Id = Menu
    Else
        Set p = WinOf(Parent)
        If Not p Is Nothing Then n.Owner = TopOf(p).Handle
        n.IsTop = True
        n.Managed = Not ((Style And &H80000000) <> 0 And (ExStyle And &H8000088) <> 0)     ' a WS_POPUP that is topmost, a tool or never active
        n.IsPlaced = X <> &H80000000
        If X = &H80000000 Then NextPlace X, Y
        If W = &H80000000 Then W = Win32.GetSystemMetrics(0) * 3 \ 4: H = Win32.GetSystemMetrics(1) * 3 \ 4
    End If
    n.X = X: n.Y = Y
    n.W = IIf(W < 0, 0, W): n.H = IIf(H < 0, 0, H)
    n.Handle = XMake(n)
    If n.Handle = 0 Then Exit Function
    Enter n
    MakeWindow = n.Handle
    PutAfter n, IIf(n.IsTop, 0, 1)
    If Not n.IsTop Then XLib.XLowerWindow Dpy, n.Handle                   ' (the server puts a new one in front; a guest would be under its neighbours)
    If n.IsTop And Menu <> 0 Then Win32.SetMenu n.Handle, Menu
    cs(0) = Param: cs(1) = Instance: cs(2) = Menu: cs(3) = Parent                            ' CREATESTRUCTW
    MemLong(VarPtr(cs(4))) = n.H: MemLong(VarPtr(cs(4)) + 4) = n.W
    MemLong(VarPtr(cs(5))) = n.Y: MemLong(VarPtr(cs(5)) + 4) = n.X
    MemLong(VarPtr(cs(6))) = Style
    name = k.Name
    cs(7) = StrPtr(Title): cs(8) = StrPtr(name)
    MemLong(VarPtr(cs(9))) = ExStyle
    If SendTo(n, 129, 0, VarPtr(cs(0))) = 0 Then CloseWindow n.Handle: MakeWindow = 0: Exit Function       ' WM_NCCREATE
    r(0) = n.X: r(1) = n.Y: r(2) = n.X + n.W: r(3) = n.Y + n.H
    SendTo n, 131, 0, VarPtr(r(0))                                                           ' WM_NCCALCSIZE
    TakeInsets n, r, n.X, n.Y
    If SendTo(n, 1, 0, VarPtr(cs(0))) = -1 Then CloseWindow n.Handle: MakeWindow = 0: Exit Function        ' WM_CREATE
    If WinOf(MakeWindow) Is Nothing Then MakeWindow = 0: Exit Function
    n.NeedSize = (Style And &HC0000000) = 0
    If Not n.NeedSize Then TellSize n: TellPlace n
    If n.Parent <> 0 And (n.ExStyle And 4) = 0 Then SendTo p, 528, 1 + TwoWords(0, n.Id), n.Handle         ' WM_PARENTNOTIFY
    If (Style And &H10000000) <> 0 Then ShowAs n, IIf(n.IsTop, 5, 8)
End Function

' WS_EX_WINDOWEDGE is what the styles say, never what the program does.
Public Sub SetEdge(ByVal w As WinData)
    w.ExStyle = w.ExStyle And Not 256
    If (w.Style And &H40000) <> 0 Then
        w.ExStyle = w.ExStyle Or 256
    ElseIf (w.Style And &H400000) <> 0 And (w.ExStyle And 1) = 0 Then
        w.ExStyle = w.ExStyle Or 256
    End If
End Sub

' Where the next window without a place of its own comes, as Windows does it: each a step further down.
Private Sub NextPlace(ByRef X As Long, ByRef Y As Long)
    Static turn As Long
    Dim s As Long, a(0 To 3) As Long
    WorkArea a
    s = Win32.GetSystemMetrics(4) + Win32.GetSystemMetrics(33) - 1
    turn = turn Mod 10 + 1
    X = a(0) + turn * s: Y = a(1) + turn * s
End Sub

' DestroyWindow
Public Function CloseWindow(ByVal Handle As LongLong) As Boolean
    Dim w As WinData, k As WinData, nx As WinData, p As WinData
    Set w = WinOf(Handle)
    If w Is Nothing Then Exit Function
    If w.Going Then Exit Function
    w.Going = True
    CloseWindow = True
    If w.Parent <> 0 And (w.ExStyle And 4) = 0 Then
        Set p = WinOf(w.Parent)
        SendTo p, 528, 2 + TwoWords(0, w.Id), Handle                      ' WM_PARENTNOTIFY
    End If
    If w.IsTop Then
        If ActiveTop = Handle Then ActivateNext w
        If w.IsShown Then SetPos w, 0, 0, 0, 0, 0, 151                     ' SWP_HIDEWINDOW, NOACTIVATE, NOZORDER, NOSIZE, NOMOVE
    Else
        ShowAs w, 0
    End If
    If w.IsTop Then
        ' what it owns goes first
        Set k = Root.FirstKid
        Do Until k Is Nothing
            Set nx = k.NextKid
            If k.Owner = Handle And Not k.Going Then
                CloseWindow k.Handle
                Set nx = Root.FirstKid
            End If
            Set k = nx
        Loop
    End If
    TellGone w
    FreeWindow w
End Function

' WM_DESTROY: the parent before what is in it.
Private Sub TellGone(ByVal w As WinData)
    Dim k As WinData, nx As WinData
    If CaptureWnd = w.Handle Then CaptureLost                             ' (it hears nothing of it, as in Windows)
    If w.Host <> 0 Then LeaveHost w
    If FocusWnd = w.Handle And w.Parent <> 0 Then FocusOn w.Parent, True
    SendTo w, 2, 0, 0
    Set k = w.FirstKid
    Do Until k Is Nothing
        Set nx = k.NextKid
        If WinOf(k.Handle) Is k Then TellGone k
        Set k = nx
    Loop
    If FocusWnd = w.Handle And w.Parent <> 0 Then FocusOn w.Parent, True
End Sub

' WM_NCDESTROY: what is in it first.
Private Sub FreeWindow(ByVal w As WinData)
    Dim h As LongLong
    h = w.Handle
    w.Going = True
    Do Until w.FirstKid Is Nothing
        FreeWindow w.FirstKid
    Loop
    If FocusWnd = h Then FocusWnd = 0
    If ActiveTop = h Then ActiveTop = 0
    If CaptureWnd = h Then CaptureLost
    SendTo w, 130, 0, 0
    ForgetWindow h
    DropDcs h
    If w.Host <> 0 Then AskOwner AskIs, w.Host, 2
    TakeOut w
    XClose w
    Leave w
    w.Handle = 0
End Sub

' ---------------------------------------------------------------- places

' What NCCALCSIZE left: R is the client area, the window's corner is at X, Y.
Private Sub TakeInsets(ByVal w As WinData, R() As Long, ByVal X As Long, ByVal Y As Long)
    Dim o(0 To 3) As Long
    If w.Managed Then
        FrameOf w.Style, w.ExStyle, o
        If w.HasFrame Then o(0) = w.OutLeft: o(1) = w.OutTop: o(2) = w.OutRight: o(3) = w.OutBottom
        w.OutLeft = o(0): w.OutTop = o(1): w.OutRight = o(2): w.OutBottom = o(3)
    End If
    w.InLeft = R(0) - X: w.InTop = R(1) - Y
    w.InRight = X + w.W - R(2): w.InBottom = Y + w.H - R(3)
    If w.InRight < 0 Then w.InRight = 0
    If w.InBottom < 0 Then w.InBottom = 0
End Sub

' The window manager draws its caption and its border. (A mere line around it is drawn here.)
Public Function HasManagerFrame(ByVal Style As LongLong) As Boolean
    HasManagerFrame = (Style And &HC00000) = &HC00000 Or (Style And &H40000) <> 0
End Function

' How much of each side is not client area, for a window of these styles (WM_NCCALCSIZE, AdjustWindowRectEx).
Public Sub Around(ByVal w As WinData, ByVal Style As LongLong, ByVal ExStyle As LongLong, ByVal IsManaged As Boolean, R() As Long)
    Dim i As Long, o(0 To 3) As Long, h As LongLong, c(0 To 3) As LongLong
    If Not w Is Nothing Then h = w.Handle
    If IsManaged And HasManagerFrame(Style) Then
        If w Is Nothing Then
            FrameOf Style, ExStyle, o
        ElseIf w.HasFrame Then
            o(0) = w.OutLeft: o(1) = w.OutTop: o(2) = w.OutRight: o(3) = w.OutBottom
        Else
            FrameOf Style, ExStyle, o
        End If
        Style = Style And Not &HC40000
        ExStyle = ExStyle And Not 257
    End If
    If (Style And &H40C00000) = &H40C00000 And CaptionProc <> 0 Then
        c(0) = Style: c(1) = ExStyle
        CallProc CaptionProc, h, CAPTION_INSETS, VarPtr(c(0)), 0
        MemCopy VarPtr(R(0)), VarPtr(c(2)), 16
    Else
        Frames.FrameInsets h, Style, ExStyle, R
    End If
    For i = 0 To 3: R(i) = R(i) + o(i): Next
End Sub

' SetWindowPos. IsState: it is being minimized, maximized or restored.
Public Function SetPos(ByVal w As WinData, ByVal After As LongLong, ByVal X As Long, ByVal Y As Long, ByVal CX As Long, ByVal CY As Long, ByVal Flags As Long, _
    Optional ByVal IsState As Boolean) As Boolean
    Dim wp(0 To 4) As LongLong, p As LongLong, nc(0 To 6) As LongLong, r(0 To 3) As Long, was(0 To 7) As Long, oldArea As RectList, a As RectList
    Dim handle As LongLong, dx As Long, dy As Long, top As WinData, redo As Long, k As WinData, bx As Long, by As Long, nx As Long, ny As Long, oldClient As RectList, fresh As Boolean, raised As Boolean
    handle = w.Handle
    p = VarPtr(wp(0))
    wp(0) = handle: wp(1) = After
    MemLong(p + 16) = X: MemLong(p + 20) = Y: MemLong(p + 24) = CX: MemLong(p + 28) = CY: MemLong(p + 32) = Flags
    If (Flags And 1024) = 0 Then
        SendTo w, 70, 0, p                                                ' WM_WINDOWPOSCHANGING
        If w.Handle = 0 Then Exit Function
        After = wp(1): Flags = MemLong(p + 32)
        X = MemLong(p + 16): Y = MemLong(p + 20): CX = MemLong(p + 24): CY = MemLong(p + 28)
    End If
    If (Flags And 2) <> 0 Then X = w.X: Y = w.Y
    If (Flags And 1) <> 0 Then CX = w.W: CY = w.H
    SetPos = True
    If CX < 0 Then CX = 0
    If CY < 0 Then CY = 0
    If CX > 32767 Then CX = 32767
    If CY > 32767 Then CY = 32767
    If CX = w.W And CY = w.H Then Flags = Flags Or 1 Else Flags = Flags And Not 1
    If X = w.X And Y = w.Y And Not w.NewPlace Then Flags = Flags Or 2 Else Flags = Flags And Not 2
    fresh = w.NewPlace
    w.NewPlace = False
    If w.IsShown Then Flags = Flags And Not 64 Else Flags = Flags And Not 128
    If (Flags And 4) = 0 Then
        If After = -1 And (w.ExStyle And 8) = 0 Then
            w.ExStyle = w.ExStyle Or 8: XAbove w
        ElseIf After = -2 And (w.ExStyle And 8) <> 0 Then
            w.ExStyle = w.ExStyle And Not 8: XAbove w
        ElseIf InPlace(w, After) Then
            Flags = Flags Or 4
        End If
        If After = handle Then Flags = Flags Or 4
    End If
    If Not IsSeen(w) And (Flags And 64) = 0 Then Flags = Flags Or 8
    Set top = TopOf(w)
    was(0) = w.X: was(1) = w.Y: was(2) = w.ClientW: was(3) = w.ClientH: was(4) = w.InLeft: was(5) = w.InTop
    was(6) = w.InLeft - w.OutLeft: was(7) = w.InTop - w.OutTop
    PlaceOn w, bx, by
    Set oldArea = AreaOf(w, PART_ALL)
    Set oldClient = AreaOf(w, PART_INSIDE)

    ' the client area in the new place
    If (Flags And 33) <> 1 Then                                           ' (another size, or SWP_FRAMECHANGED)
        MemLong(VarPtr(nc(0))) = X: MemLong(VarPtr(nc(0)) + 4) = Y
        MemLong(VarPtr(nc(0)) + 8) = X + CX: MemLong(VarPtr(nc(0)) + 12) = Y + CY
        MemLong(VarPtr(nc(2))) = w.X: MemLong(VarPtr(nc(2)) + 4) = w.Y
        MemLong(VarPtr(nc(2)) + 8) = w.X + w.W: MemLong(VarPtr(nc(2)) + 12) = w.Y + w.H
        nc(6) = p
        redo = SendTo(w, 131, 1, VarPtr(nc(0)))                           ' WM_NCCALCSIZE
        If w.Handle = 0 Then Exit Function
        MemCopy VarPtr(r(0)), VarPtr(nc(0)), 16
        w.X = X: w.Y = Y: w.W = CX: w.H = CY
        TakeInsets w, r, X, Y
    Else
        w.X = X: w.Y = Y
    End If
    If (Flags And 4) = 0 Then
        TakeOut w: PutAfter w, After
    ElseIf w.IsTop And (Flags And 144) = 0 Then
        If ActiveTop <> handle Then TakeOut w: PutAfter w, 0: raised = True      ' (the active window comes to the front anyway)
    End If
    If (Flags And 64) <> 0 Then w.Style = w.Style Or &H10000000
    If (Flags And 128) <> 0 Then w.Style = w.Style And Not &H10000000
    If (Flags And 199) <> 7 Or (Flags And 32) <> 0 Then
        MouseCheck = True
        If w.IsTop And w.IsShown And Not IsState Then FitSheet w, w.W - w.OutLeft - w.OutRight, w.H - w.OutTop - w.OutBottom
        If w.IsTop And w.IsShown And w.Sheet = 0 Then FitSheet w, w.W - w.OutLeft - w.OutRight, w.H - w.OutTop - w.OutBottom
        XPlace w, IIf(raised, Flags And Not 4, Flags), IsState
        If w.InLeft - w.OutLeft <> was(6) Or w.InTop - w.OutTop <> was(7) Then
            Set k = w.FirstKid
            Do Until k Is Nothing
                XPlace k, 0, False
                Set k = k.NextKid
            Loop
        End If
        If top.Sheet <> 0 Then FitDcs top

        ' what stays on the screen is moved, the rest is painted again
        If (Flags And 8) = 0 Then
            Set a = AreaOf(w, PART_ALL)
            If oldArea.Count > 0 And a.Count > 0 Then
                PlaceOn w, nx, ny
                If (w.Kind.Style And 3) <> 0 And (Flags And 1) = 0 Then redo = redo Or 768
                If (Flags And 256) = 0 And (redo And 768) = 0 And Not w.NoDraw Then
                    dx = nx + w.InLeft - bx - was(4): dy = ny + w.InTop - by - was(5)
                    If (Flags And 33) = 1 Then dx = nx - bx: dy = ny - by: Set oldClient = Shifted(oldArea, 0, 0)
                    oldClient.Shift dx, dy
                    oldClient.KeepList AreaOf(w, IIf((Flags And 33) = 1, PART_ALL, PART_INSIDE))
                    oldClient.Shift -dx, -dy
                    MoveBits PlaceOn(w, nx, ny), oldClient, dx, dy
                    oldClient.Shift dx, dy
                    a.RemoveList oldClient
                    If (Flags And 33) <> 1 Then w.DirtyFrame = True: PaintsWait = True
                End If
            End If
            Spoil w, a, True
            If Not w.IsTop Then
                oldArea.RemoveList AreaOf(w, PART_ALL)
                If (WinOf(w.Parent).Style And &H2000000) = 0 Then oldArea.AddList a       ' (it is painted under w too)
                Spoil WinOf(w.Parent), oldArea, True
                If Not w.Shape Is Nothing Then
                    ' (a guest in it carries what was seen through it along)
                    MemLong(VarPtr(nc(0))) = w.X: MemLong(VarPtr(nc(0)) + 4) = w.Y
                    MemLong(VarPtr(nc(0)) + 8) = w.X + w.W: MemLong(VarPtr(nc(0)) + 12) = w.Y + w.H
                    SpoilRect WinOf(w.Parent), VarPtr(nc(0)), True, True
                End If
            End If
        End If
    End If

    If w.IsTop Then
        If (Flags And 128) <> 0 Then
            If ActiveTop = handle Then ActivateNext w
        ElseIf (Flags And 16) = 0 Then
            w.IsPlacing = True
            Activate w, False
            w.IsPlacing = False
        End If
    End If
    If w.Handle = 0 Then Exit Function
    If (Flags And 231) = 7 And Not IsState Then Exit Function             ' nothing changed
    If w.ClientW = was(2) And w.ClientH = was(3) And Not IsState Then Flags = Flags Or 2048
    If Not fresh And w.X + w.InLeft = was(0) + was(4) And w.Y + w.InTop = was(1) + was(5) Then Flags = Flags Or 4096
    wp(1) = BeforeIt(w)
    MemLong(p + 16) = w.X: MemLong(p + 20) = w.Y: MemLong(p + 24) = w.W: MemLong(p + 28) = w.H: MemLong(p + 32) = Flags
    SendTo w, 71, 0, p                                                    ' WM_WINDOWPOSCHANGED
End Function

Private Function Shifted(ByVal Area As RectList, ByVal Dx As Long, ByVal Dy As Long) As RectList
    Set Shifted = New RectList
    Shifted.CopyOf Area
    Shifted.Shift Dx, Dy
End Function

' It stands already where SetWindowPos would put it.
Private Function InPlace(ByVal w As WinData, ByVal After As LongLong) As Boolean
    Dim before As LongLong, b As WinData
    before = BeforeIt(w)
    Select Case After
    Case 0
        If Not w.IsTop Then InPlace = before = 0: Exit Function
        If Not w.IsShown Then InPlace = before = 0: Exit Function         ' (hidden windows in front do not count, as in Windows)
        Set b = Root.FirstKid
        Do Until b Is w
            If b.IsShown And ((b.ExStyle And 8) = 0 Or (w.ExStyle And 8) <> 0) Then Exit Function
            Set b = b.NextKid
        Loop
        InPlace = True
    Case 1: InPlace = w.NextKid Is Nothing
    Case -1: InPlace = before = 0
    Case -2: InPlace = True
    Case Else: InPlace = before = After
    End Select
End Function

' WM_SIZE and WM_MOVE as they are now.
Public Sub TellSize(ByVal w As WinData)
    SendTo w, 5, IIf((w.Style And &H20000000) <> 0, 1, IIf((w.Style And &H1000000) <> 0, 2, 0)), TwoWords(w.ClientW, w.ClientH)
End Sub

Public Sub TellPlace(ByVal w As WinData)
    Dim x As Long, y As Long
    x = w.X + w.InLeft: y = w.Y + w.InTop
    SendTo w, 3, 0, TwoWords(x, y)
End Sub

' ---------------------------------------------------------------- showing

' ShowWindow: gives whether it was shown before.
Public Function ShowAs(ByVal w As WinData, ByVal How As Long) As Boolean
    Dim flags As Long, h As LongLong, was As LongLong
    ShowAs = w.IsShown
    h = w.Handle
    was = w.Style And &H21000000
    Select Case How
    Case 0
        If Not ShowAs Then Exit Function
        SendTo w, 24, 0, 0                                                ' WM_SHOWWINDOW
        If w.Handle = 0 Then Exit Function
        If IsSeen(w) Then
            SetPos w, 0, 0, 0, 0, 0, 131 Or IIf(w.IsTop, 0, 20)
        Else
            w.Style = w.Style And Not &H10000000
            XPlace w, 7, False
        End If
        If w.Handle <> 0 And w.Parent <> 0 And FocusWnd <> 0 Then
            If FocusWnd = h Then FocusOn w.Parent
        End If
        Exit Function
    Case 2, 6, 7, 11: flags = 36: If How <> 2 Then flags = flags Or 16    ' minimized
    Case 3: flags = 32
    Case 9, 10, 1: flags = 32
    Case 4: flags = 32 Or 16
    Case Else: flags = 3: If How = 8 Then flags = flags Or 16
    End Select
    If Not w.IsTop Then flags = flags Or 16: If How <> 3 Then flags = flags Or 4
    Select Case How
    Case 1, 4, 9, 10: If was = 0 Then If ShowAs Then Exit Function Else flags = 3 Or (flags And 20)
    Case 5: If ShowAs Then Exit Function
    End Select
    If Not ShowAs Or How = 8 Then
        SendTo w, 24, 1, 0
        If w.Handle = 0 Then Exit Function
        flags = flags Or 64
    End If
    If w.Parent <> 0 And (flags And 3) = 3 Then
        If Not IsSeen(WinOf(w.Parent)) Then w.Style = w.Style Or &H10000000: XPlace w, 7, False: Exit Function
    End If
    If (flags And 3) = 3 Then
        SetPos w, 0, 0, 0, 0, 0, flags
    ElseIf How = 2 Or How = 6 Or How = 7 Or How = 11 Then
        ToState w, &H20000000, flags
    ElseIf How = 3 Then
        ToState w, &H1000000, flags
    ElseIf (was And &H20000000) <> 0 And w.WasZoomed Then
        ToState w, &H1000000, flags
    Else
        ToState w, 0, flags
    End If
    If w.Handle = 0 Then Exit Function
    If w.NeedSize Then w.NeedSize = False: TellSize w: If w.Handle <> 0 Then TellPlace w
    If How = 6 Or How = 2 Then If ActiveTop = h Then If How = 6 Then ActivateNext w
End Function

' Minimized (&H20000000), maximized (&H1000000) or neither.
Public Sub ToState(ByVal w As WinData, ByVal State As Long, ByVal Flags As Long)
    Dim was As Long, r(0 To 3) As Long, m(0 To 4) As LongLong, p As LongLong
    was = w.Style And &H21000000
    If was = 0 Then w.BackX = w.X: w.BackY = w.Y: w.BackW = w.W: w.BackH = w.H
    If State = &H20000000 Then w.WasZoomed = (was = &H1000000) Else w.WasZoomed = False
    r(0) = w.BackX: r(1) = w.BackY: r(2) = w.BackW: r(3) = w.BackH
    If State = &H1000000 Then
        BigPlace w, m
        p = VarPtr(m(0))
        r(0) = MemLong(p + 16): r(1) = MemLong(p + 20): r(2) = MemLong(p + 8): r(3) = MemLong(p + 12)
    ElseIf State = &H20000000 Then
        If w.IsTop Then r(0) = -32000: r(1) = -32000 Else r(0) = 0: r(1) = WinOf(w.Parent).ClientH - Win32.GetSystemMetrics(58)
        r(2) = Win32.GetSystemMetrics(57): r(3) = Win32.GetSystemMetrics(58)
    End If
    w.Style = (w.Style And Not &H21000000) Or State
    If w.IsTop Then XState w
    SetPos w, 0, r(0), r(1), r(2), r(3), Flags Or 32, was <> State
End Sub

' WM_GETMINMAXINFO: M is a MINMAXINFO.
Public Sub BigPlace(ByVal w As WinData, M() As LongLong)
    Dim p As LongLong, a(0 To 3) As Long, i As Long, k As WinData
    p = VarPtr(M(0))
    If w.IsTop Then
        WorkArea a
    Else
        Set k = WinOf(w.Parent)
        a(2) = k.ClientW: a(3) = k.ClientH
        Dim o(0 To 3) As Long
        Around w, w.Style And Not &H300000, w.ExStyle, False, o
        a(0) = -o(0): a(1) = -o(1): a(2) = a(2) + o(2): a(3) = a(3) + o(3)
    End If
    MemLong(p + 8) = a(2) - a(0): MemLong(p + 12) = a(3) - a(1)
    MemLong(p + 16) = a(0): MemLong(p + 20) = a(1)
    MemLong(p + 24) = Win32.GetSystemMetrics(34): MemLong(p + 28) = Win32.GetSystemMetrics(35)
    MemLong(p + 32) = Win32.GetSystemMetrics(59): MemLong(p + 36) = Win32.GetSystemMetrics(60)
    SendTo w, 36, 0, p
End Sub

' ---------------------------------------------------------------- activation and focus

' W becomes the active window. FromX: X gave it the keys already.
Public Sub Activate(ByVal w As WinData, ByVal ByMouse As Boolean, Optional ByVal FromX As Boolean)
    Dim old As WinData, h As LongLong, was As LongLong
    h = w.Handle
    If ActiveTop = h Then Exit Sub
    If (w.Style And &H40000000) <> 0 Then Exit Sub
    was = ActiveTop
    Set old = WinOf(was)
    If Not old Is Nothing Then
        SendTo old, 134, 0, h                                             ' WM_NCACTIVATE
        SendTo old, 6, 0, h                                               ' WM_ACTIVATE
        If w.Handle = 0 Or ActiveTop <> was Then Exit Sub
    End If
    ActiveTop = h
    If w.IsPlacing Then
        Dim wp(0 To 4) As LongLong
        wp(0) = h: wp(4) = 19
        SendTo w, 70, 0, VarPtr(wp(0))
    ElseIf Not FromX Then
        SetPos w, 0, 0, 0, 0, 0, 19                                       ' SWP_NOACTIVATE, NOSIZE, NOMOVE
    End If
    If was = 0 Then SendTo w, 28, 1, 0                                    ' WM_ACTIVATEAPP
    SendTo w, 134, 1, was
    SendTo w, 6, IIf(ByMouse, 2, 1), was
    If w.Handle = 0 Or ActiveTop <> h Or FromX Then Exit Sub
    XActivate w
End Sub

' The active window goes away or is hidden: another one takes its place.
Public Sub ActivateNext(ByVal w As WinData)
    Dim k As WinData
    Set k = WinOf(w.Owner)
    If Not k Is Nothing Then If Not MayBeActive(k) Then Set k = Nothing
    If k Is Nothing Then
        Set k = Root.FirstKid
        Do Until k Is Nothing
            If Not k Is w Then If MayBeActive(k) Then Exit Do
            Set k = k.NextKid
        Loop
    End If
    If k Is Nothing Then NobodyActive Else Activate k, False
End Sub

Private Function MayBeActive(ByVal w As WinData) As Boolean
    MayBeActive = (w.Style And &H38000000) = &H10000000 And (w.ExStyle And &H8000000) = 0 And w.Managed And Not w.Going
End Function

' No window of the program is active any more: another program's is.
Public Sub NobodyActive()
    Dim w As WinData
    Set w = WinOf(ActiveTop)
    If Not w Is Nothing Then
        SendTo w, 134, 0, 0
        SendTo w, 6, 0, 0
        SendTo w, 28, 0, 0
    End If
    ActiveTop = 0
    FocusOn 0
End Sub

' SetFocus: gives the window that had it. Anyway: also a disabled window.
Public Function FocusOn(ByVal hWnd As LongLong, Optional ByVal Anyway As Boolean) As LongLong
    Dim w As WinData, t As WinData, old As WinData, was As LongLong
    FocusOn = FocusWnd
    If hWnd = FocusWnd Then Exit Function
    If hWnd <> 0 Then
        Set w = WinOf(hWnd)
        If w Is Nothing Then
            FocusOn = 0
            AskOwner AskFocus, hWnd, 0, 0, 0, FocusOn
            Exit Function
        End If
        Set t = w
        Do
            If (t.Style And IIf(Anyway, &H20000000, &H28000000)) <> 0 Then FocusOn = 0: Exit Function      ' minimized, disabled
            If t.Parent = 0 Then Exit Do
            Set t = WinOf(t.Parent)
        Loop
        If t.Host <> 0 Then
            was = -1
            AskOwner AskTake, t.Host, hWnd, 0, 0, was
            If was = -1 Or w.Handle = 0 Then FocusOn = 0: Exit Function
            If FocusOn = 0 Then FocusOn = was
        ElseIf t.Handle <> ActiveTop Then
            Activate t, False
            If ActiveTop <> t.Handle Or w.Handle = 0 Then FocusOn = 0: Exit Function
            FocusOn = FocusWnd                                            ' (perhaps w already: it hears of it again, as in Windows)
        End If
    End If
    SettleComposition
    was = FocusWnd
    Set old = WinOf(was)
    FocusWnd = hWnd
    If old Is Nothing Then
        If was <> 0 Then TellOthers TellLose, hWnd
    ElseIf TopOf(old).Host <> 0 Then
        If hWnd = 0 Then TellOthers TellLose, 0 Else If t.Host = 0 Then TellOthers TellLose, hWnd
    End If
    If Not old Is Nothing Then SendTo old, 8, hWnd, 0                      ' WM_KILLFOCUS
    If hWnd <> 0 And FocusWnd = hWnd Then SendTo w, 7, FocusOn, 0           ' WM_SETFOCUS
End Function

' EnableWindow: gives whether it was disabled before.
Public Function Allow(ByVal w As WinData, ByVal IsOn As Boolean) As Boolean
    Allow = (w.Style And &H8000000) <> 0
    If Not IsOn Then SendTo w, 31, 0, 0                                   ' WM_CANCELMODE (also when it is disabled already)
    If Not IsOn And FocusWnd = w.Handle Then FocusOn 0
    If Allow <> IsOn Then Exit Function
    If IsOn Then
        w.Style = w.Style And Not &H8000000
    Else
        w.Style = w.Style Or &H8000000
    End If
    SendTo w, 10, IIf(IsOn, 1, 0), 0                                      ' WM_ENABLE
End Function

' ---------------------------------------------------------------- the mouse for one window

Public Function Capture(ByVal hWnd As LongLong) As LongLong
    Dim old As WinData
    Capture = CaptureWnd
    If WinOf(hWnd) Is Nothing Then Exit Function
    CaptureWnd = hWnd
    If Capture <> hWnd Then XCapture True
    Set old = WinOf(Capture)
    If Not old Is Nothing Then SendTo old, 533, 0, hWnd                   ' WM_CAPTURECHANGED
End Function

Public Sub LetGo()
    Dim old As WinData
    If CaptureWnd = 0 Then Exit Sub
    Set old = WinOf(CaptureWnd)
    CaptureLost
    If Not old Is Nothing Then SendTo old, 533, 0, 0
End Sub

' A loop that runs while its window has the mouse may be about to wait: it has to look again.
Private Sub CaptureLost()
    CaptureWnd = 0
    XCapture False
    MouseCheck = True
    WakeUp
End Sub
