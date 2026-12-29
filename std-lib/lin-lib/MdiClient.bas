Attribute VB_Name = "MdiClient"
' Windows' MDI: the class MDICLIENT, whose children are windows with captions (Captions.bas), and what the frame and the children give to it.
Option Explicit

Private Const DEFAULT_PLACE As Long = &H80000000
Private Const WORK_OUT_BARS As Long = 63             ' the client posts this to itself: a child was moved
Private Const LIST_LONGEST As Long = 9

' ---------------------------------------------------------------- making

' CreateWindowExW with WS_EX_MDICHILD: the client says where the child stands and which styles it has, and it becomes the active one.
Public Function MdiCreate(ByVal ExStyle As Long, ByVal Class As LongPtr, ByVal Title As LongPtr, ByVal Style As Long, _
        ByVal X As Long, ByVal Y As Long, _
        ByVal W As Long, ByVal H As Long, ByVal Client As LongPtr, ByVal Instance As LongPtr, ByVal Param As LongPtr) As LongPtr
    Dim d As MdiData, k As MdiKid, r As Long
    Set d = DataOf(Client)
    If d Is Nothing Then Exit Function
    If d.TakesAll Then
        Style = Style Or &H44000000                                   ' WS_CHILD, WS_CLIPSIBLINGS
    Else
        Style = (Style And &H31300000) Or &H54CF0000                  ' (all that a frame can have)
    End If
    DefaultPlace d, X, Y, W, H
    If (Style And &H10000000) <> 0 And d.Active <> 0 Then If Win32.IsZoomed(d.Active) <> 0 Then r = Win32.ShowWindow(d.Active, 9)
    MdiCreate = Win32.CreateWindowExW(ExStyle And Not 64, Class, Title, Style, X, Y, W, H, Client, 0, Instance, Param)
    If MdiCreate = 0 Then Exit Function
    r = Win32.SetWindowLongPtrW(MdiCreate, -20, Win32.GetWindowLongPtrW(MdiCreate, -20) Or 64) <> 0      ' WS_EX_MDICHILD
    Set k = d.KidOf(MdiCreate)
    If k Is Nothing Then                                              ' (its own procedure was not there yet at the start)
        Set k = d.Add(MdiCreate)
        ListIds d
        SizeTold d, k, 0
        If k.State = 2 Then FillClient d, MdiCreate
    End If
    If (Style And &H10000000) <> 0 Then
        If (Style And &H20000000) <> 0 And d.Active <> 0 And d.Active <> MdiCreate Then ToBack MdiCreate Else MakeActive d, MdiCreate      ' (minimized: behind)
        ListKids d
    Else
        ListIds d
    End If
    AskBars d
End Function

' Children without a place of their own stand a step further down each; the size leaves room for some of them.
Private Sub DefaultPlace(ByVal D As MdiData, ByRef X As Long, ByRef Y As Long, ByRef W As Long, ByRef H As Long)
    Dim r(0 To 3) As Long, s As Long, n As Long
    Win32.GetClientRect D.Client, VarPtr(r(0))
    s = StepSize()
    n = r(3) \ (3 * s)
    If W = DEFAULT_PLACE Or W = 0 Then W = r(2) - n * s
    If H = DEFAULT_PLACE Or H = 0 Then H = r(3) - n * s
    If X = DEFAULT_PLACE Then
        X = (D.Turn Mod (n + 1)) * s: Y = X
    End If
    D.Turn = D.Turn + 1
End Sub

Private Function StepSize() As Long
    StepSize = Win32.GetSystemMetrics(31) + Win32.GetSystemMetrics(33)                 ' SM_CYSIZE, SM_CYSIZEFRAME
End Function

Private Function DataOf(ByVal Client As LongLong) As MdiData
    Dim p As LongLong
    If Client = 0 Then Exit Function
    p = Win32.GetPropW(Client, StrPtr("UBE.Mdi"))
    If p <> 0 Then Set DataOf = ObjectAt(p)
End Function

Private Function ObjectAt(ByVal P As LongLong) As MdiData
    Dim o As MdiData
    MemLongLong(VarPtr(o)) = P
    Set ObjectAt = o
    MemLongLong(VarPtr(o)) = 0
End Function

' The window's own reference goes.
Private Sub LetGo(ByVal P As LongLong)
    Dim o As MdiData
    MemLongLong(VarPtr(o)) = P
End Sub

' ---------------------------------------------------------------- the client window

Public Function MdiProc(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Dim d As MdiData, k As MdiKid, r As Long
    Set d = DataOf(hWnd)
    If d Is Nothing Then
        If Msg = 1 Then BeginClient hWnd, MemLongLong(L)
        MdiProc = Win32.DefWindowProcW(hWnd, Msg, W, L)
        Exit Function
    End If
    Select Case Msg
    Case 5                                                            ' WM_SIZE
        If d.Active <> 0 Then
            Set k = d.KidOf(d.Active)
            If k.State = 2 Then FillClient d, d.Active
        End If
        AskBars d
    Case 7                                                            ' WM_SETFOCUS: the active child has it
        If d.Active <> 0 Then If Win32.IsIconic(d.Active) = 0 Then r = Win32.SetFocus(d.Active)
    Case WORK_OUT_BARS: If d.Waits Then d.Waits = False: SetBars d
    Case 130                                                          ' WM_NCDESTROY
        r = Win32.RemovePropW(hWnd, StrPtr("UBE.Mdi")) <> 0
        LetGo ObjPtr(d)
        MdiProc = Win32.DefWindowProcW(hWnd, Msg, W, L)
    Case 276, 277: Scroll d, Msg - 276, W And 65535, CLng(W \ 65536)
    Case 528                                                          ' WM_PARENTNOTIFY: a click in a child makes it the active one
        If W = 513 Or W = 516 Or W = 519 Then ClickedAt d, L
    Case 544: MdiProc = CreateFrom(hWnd, L)                           ' WM_MDICREATE
    Case 545: CloseKid d, W                                           ' WM_MDIDESTROY
    Case 546: If Not d.KidOf(W) Is Nothing Then MakeActive d, W       ' WM_MDIACTIVATE
    Case 547: r = Win32.ShowWindow(W, 9)                              ' WM_MDIRESTORE
    Case 548: GoNext d, W, L <> 0                                     ' WM_MDINEXT
    Case 549: If CanBeBig(W) Then r = Win32.ShowWindow(W, 3)                            ' WM_MDIMAXIMIZE
    Case 550: MdiProc = Tile(d, (W And 1) <> 0, (W And 2) <> 0)       ' WM_MDITILE
    Case 551: MdiProc = Cascade(d, (W And 2) <> 0)                    ' WM_MDICASCADE
    Case 552: ArrangeIcons d: SetBars d, True                                        ' WM_MDIICONARRANGE
    Case 553                                                          ' WM_MDIGETACTIVE
        MdiProc = d.Active
        If L <> 0 Then MemLong(L) = IIf(d.Active <> 0, -(Win32.IsZoomed(d.Active) <> 0), 0)
    Case 560: MdiProc = TakeMenus(d, W, L)                            ' WM_MDISETMENU
    Case 564: ListKids d                                              ' WM_MDIREFRESHMENU
    Case Else: MdiProc = Win32.DefWindowProcW(hWnd, Msg, W, L)
    End Select
End Function

' P: its CLIENTCREATESTRUCT.
Private Sub BeginClient(ByVal hWnd As LongLong, ByVal P As LongLong)
    Dim d As MdiData, s As LongLong, r As Long
    Set d = New MdiData
    d.Client = hWnd
    d.Frame = Win32.GetAncestor(hWnd, 1)                              ' GA_PARENT
    If P <> 0 Then d.ListMenu = MemLongLong(P): d.FirstId = MemLong(P + 8)
    d.Title = TextOf(d.Frame)
    s = Win32.GetWindowLongPtrW(hWnd, -16)
    d.HasBars = (s And &H300000) <> 0
    d.TakesAll = (s And 1) <> 0
    If d.HasBars Then PutBar d, 0, 0, 0, 1, 1: PutBar d, 1, 0, 0, 1, 1
    r = Win32.SetPropW(hWnd, StrPtr("UBE.Mdi"), ObjPtr(d))
    s = ObjPtr(d)
    MemLongLong(VarPtr(d)) = 0                                        ' (the window keeps this reference)
End Sub

Private Function CreateFrom(ByVal Client As LongLong, ByVal P As LongLong) As LongLong      ' MDICREATESTRUCTW
    CreateFrom = MdiCreate(0, MemLongLong(P), MemLongLong(P + 8), MemLong(P + 40), MemLong(P + 24), MemLong(P + 28), MemLong(P + 32), _
        MemLong(P + 36), Client, MemLongLong(P + 16), MemLongLong(P + 48))
End Function

Private Function TextOf(ByVal hWnd As LongLong) As String
    Dim s As String, n As Long
    n = Win32.GetWindowTextLengthW(hWnd)
    s = Space$(n + 1)
    n = Win32.GetWindowTextW(hWnd, StrPtr(s), n + 1)
    TextOf = Left$(s, n)
End Function

Private Function CanBeActive(ByVal hWnd As LongLong) As Boolean
    CanBeActive = (Win32.GetWindowLongPtrW(hWnd, -16) And &H18000000) = &H10000000       ' visible, not disabled
End Function

Private Function CanBeBig(ByVal hWnd As LongLong) As Boolean
    CanBeBig = (Win32.GetWindowLongPtrW(hWnd, -16) And &H10000) <> 0        ' WS_MAXIMIZEBOX
End Function

' ---------------------------------------------------------------- the active child

' hWnd becomes the active child, 0: none is. IsMoving: it gets a new place now, and comes to the front with that.
Private Sub MakeActive(ByVal D As MdiData, ByVal hWnd As LongLong, Optional ByVal IsMoving As Boolean)
    Dim old As LongLong, big As Boolean, r As Long
    old = D.Active
    If hWnd = old Then Exit Sub
    If hWnd <> 0 Then
        If (Win32.GetWindowLongPtrW(hWnd, -16) And &H8000000) <> 0 Then ToFront hWnd: Exit Sub      ' (disabled: only shown in front)
    End If
    If old <> 0 Then
        big = (Win32.IsZoomed(old) <> 0) And Not (IsMoving And StateOf(hWnd) = 2 And CanBeBig(hWnd))      ' (else SizeTold does it)
        Win32.SendMessageW old, 134, 0, 0                             ' WM_NCACTIVATE
        Win32.SendMessageW old, 546, old, hWnd                        ' WM_MDIACTIVATE
    End If
    D.Active = hWnd
    InList D, hWnd
    If hWnd = 0 Then TitleNow D: CheckList D: Exit Sub
    D.IsBusy = True
    If big And CanBeBig(hWnd) Then r = Win32.ShowWindow(hWnd, 3)
    If big Then If IsMoving And Not CanBeBig(hWnd) Then r = Win32.ShowWindow(old, 4) Else Unzoom D.KidOf(old)
    If Not IsMoving Then ToFront hWnd
    D.IsBusy = False
    BarNow D
    CheckList D
    Win32.SendMessageW hWnd, 134, 1, 0
    If Win32.GetActiveWindow() = Win32.GetAncestor(D.Client, 2) Then
        If Win32.GetFocus() = D.Client Then Win32.SendMessageW D.Client, 7, D.Client, 0 Else r = Win32.SetFocus(D.Client)
    End If
    Win32.SendMessageW hWnd, 546, old, hWnd
End Sub

Private Sub ToFront(ByVal hWnd As LongLong)
    Dim r As Long
    r = Win32.SetWindowPos(hWnd, 0, 0, 0, 0, 0, 19)                   ' SWP_NOSIZE, NOMOVE, NOACTIVATE
End Sub

Private Sub ToBack(ByVal hWnd As LongLong)
    Dim r As Long
    r = Win32.SetWindowPos(hWnd, 1, 0, 0, 0, 0, 19)
End Sub

' The child after hWnd (before it with Back) that can be the active one; 0 for no other.
Private Function NextOf(ByVal hWnd As LongLong, ByVal Back As Boolean) As LongLong
    Dim h As LongLong
    h = hWnd
    Do
        h = Win32.GetWindow(h, IIf(Back, 3, 2))                       ' GW_HWNDPREV, GW_HWNDNEXT
        If h = 0 Then h = Win32.GetWindow(hWnd, IIf(Back, 1, 0))      ' GW_HWNDLAST, GW_HWNDFIRST
        If h = hWnd Then Exit Function
        If CanBeActive(h) Then NextOf = h: Exit Function
    Loop
End Function

Private Sub GoNext(ByVal D As MdiData, ByVal From As LongLong, ByVal Back As Boolean)
    Dim h As LongLong, stays As Boolean
    If From = 0 Then From = D.Active
    If From = 0 Then Exit Sub
    h = NextOf(From, Back)
    If h = 0 Then Exit Sub
    stays = Back Or (Win32.IsZoomed(From) <> 0 And Not CanBeBig(h))
    MakeActive D, h
    If Not stays Then ToBack From
End Sub

Private Sub ClickedAt(ByVal D As MdiData, ByVal L As LongLong)
    Dim x As Long, y As Long, h As LongLong, r(0 To 3) As Long, p(0 To 1) As Long
    Win32.ClientToScreen D.Client, VarPtr(p(0))
    x = p(0) + PlaceIn(L, 0): y = p(1) + PlaceIn(L, 16)
    Win32.GetClientRect D.Client, VarPtr(r(0))
    If x >= p(0) + r(2) Or y >= p(1) + r(3) Then Exit Sub
    h = Win32.GetWindow(D.Client, 5)                                  ' GW_CHILD
    Do Until h = 0
        Win32.GetWindowRect h, VarPtr(r(0))
        If CanBeActive(h) And x >= r(0) And x < r(2) And y >= r(1) And y < r(3) Then
            If h <> D.Active Then MakeActive D, h
            Exit Sub
        End If
        h = Win32.GetWindow(h, 2)
    Loop
End Sub

Private Function PlaceIn(ByVal L As LongLong, ByVal Shift As Long) As Long
    PlaceIn = (L \ IIf(Shift = 0, 1, 65536)) And 65535
    If PlaceIn > 32767 Then PlaceIn = PlaceIn - 65536
End Function

' WM_MDIDESTROY
Private Sub CloseKid(ByVal D As MdiData, ByVal hWnd As LongLong)
    Dim h As LongLong, r As Long
    If D.KidOf(hWnd) Is Nothing Then Exit Sub
    If hWnd = D.Active Then h = NextOf(hWnd, False): If h <> 0 Then MakeActive D, h
    r = Win32.ShowWindow(hWnd, 0)
    If hWnd = D.Active Then MakeActive D, 0: If Win32.GetFocus() = hWnd Then r = Win32.SetFocus(D.Client)
    r = Win32.DestroyWindow(hWnd)
End Sub

' ---------------------------------------------------------------- arranging

' The children that take part, from the front to the back: those with a caption.
Private Function Normal(ByVal D As MdiData, ByVal OnlyEnabled As Boolean, List() As LongLong, ByRef Icons As Long) As Long
    Dim h As LongLong, s As LongLong
    ReDim List(0 To D.Count)
    h = Win32.GetWindow(D.Client, 5)
    Do Until h = 0
        s = Win32.GetWindowLongPtrW(h, -16)
        If (s And &H10000000) <> 0 Then
            If (s And &H20000000) <> 0 Then
                Icons = Icons + 1
            ElseIf (s And &HC00000) = &HC00000 And (Not OnlyEnabled Or (s And &H8000000) = 0) Then
                List(Normal) = h
                Normal = Normal + 1
            End If
        End If
        h = Win32.GetWindow(h, 2)
    Loop
End Function

' The area for them: the client without the lowest row of the minimized ones, which are put in order first.
Private Function Room(ByVal D As MdiData, ByVal OnlyEnabled As Boolean, List() As LongLong, R() As Long) As Long
    Dim icons As Long, n As Long
    D.Waits = True                                                    ' (the scroll bars go and stay away: all will be seen)
    If D.Active <> 0 Then If Win32.IsZoomed(D.Active) <> 0 And Win32.IsWindowVisible(D.Active) <> 0 Then n = Win32.ShowWindow(D.Active, 9)
    Room = Normal(D, OnlyEnabled, List, icons)
    If D.HasBars Then PutBar D, 0, 0, 0, 1, 1: PutBar D, 1, 0, 0, 1, 1
    Win32.GetClientRect D.Client, VarPtr(R(0))
    If icons = 0 Then Exit Function
    ArrangeIcons D
    R(3) = R(3) - Win32.GetSystemMetrics(58)
End Function

Private Function Tile(ByVal D As MdiData, ByVal Across As Boolean, ByVal OnlyEnabled As Boolean) As Long
    Dim list() As LongLong, r(0 To 3) As Long, n As Long, i As Long, c As Long, columns As Long, rows As Long, more As Long, k As Long, high As Long
    n = Room(D, OnlyEnabled, list, r)
    Tile = n
    If n = 0 Then D.Waits = False: Exit Function
    rows = Int(Sqr(n) + 0.0001)
    columns = n \ rows
    If Across Then i = rows: rows = columns: columns = i
    more = n - rows * columns
    i = 0
    For c = 0 To columns - 1
        k = rows: If c >= columns - more Then k = k + 1               ' (the last columns take one more)
        high = r(3) \ k
        For k = 0 To k - 1
            PutAt list(i), (r(2) \ columns) * c, high * k, r(2) \ columns, high
            i = i + 1
        Next
    Next
    D.Waits = False
End Function

Private Function Cascade(ByVal D As MdiData, ByVal OnlyEnabled As Boolean) As Long
    Dim list() As LongLong, r(0 To 3) As Long, n As Long, i As Long, s As Long, most As Long, at As Long
    n = Room(D, OnlyEnabled, list, r)
    Cascade = n
    s = StepSize()
    most = r(3) \ (3 * s)
    For i = n - 1 To 0 Step -1
        at = ((n - 1 - i) Mod (most + 1)) * s
        PutAt list(i), at, at, r(2) - most * s, r(3) - most * s
    Next
    D.Waits = False
End Function

' (One that cannot be sized keeps its size.)
Private Sub PutAt(ByVal hWnd As LongLong, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long)
    Dim r As Long
    r = Win32.SetWindowPos(hWnd, 0, X, Y, W, H, IIf((Win32.GetWindowLongPtrW(hWnd, -16) And &H40000) <> 0, 20, 21))
End Sub

' The client area as it is without scroll bars.
Private Sub FullClient(ByVal D As MdiData, R() As Long)
    Dim s As LongLong
    Win32.GetClientRect D.Client, VarPtr(R(0))
    s = Win32.GetWindowLongPtrW(D.Client, -16)
    If (s And &H200000) <> 0 Then R(2) = R(2) + Win32.GetSystemMetrics(2)      ' WS_VSCROLL, SM_CXVSCROLL
    If (s And &H100000) <> 0 Then R(3) = R(3) + Win32.GetSystemMetrics(3)      ' WS_HSCROLL, SM_CYHSCROLL
End Sub

' The minimized children in rows from the bottom up, in the order in which they stand.
Private Sub ArrangeIcons(ByVal D As MdiData)
    Dim list() As LongLong, key() As Long, i As Long, n As Long, r(0 To 3) As Long, h As LongLong, k As Long, perRow As Long
    Dim wide As Long, high As Long, m As Long
    ReDim list(0 To D.Count): ReDim key(0 To D.Count)
    wide = Win32.GetSystemMetrics(57): high = Win32.GetSystemMetrics(58)      ' SM_CXMINIMIZED
    h = Win32.GetWindow(D.Client, 5)
    Do Until h = 0
        If Win32.IsIconic(h) <> 0 And Win32.IsWindowVisible(h) <> 0 Then
            Win32.GetWindowRect h, VarPtr(r(0))
            Win32.ScreenToClient D.Client, VarPtr(r(0))
            k = -r(1) * 1000 + r(0)
            For i = n To 1 Step -1
                If key(i - 1) <= k Then Exit For
                key(i) = key(i - 1): list(i) = list(i - 1)
            Next
            key(i) = k: list(i) = h
            n = n + 1
        End If
        h = Win32.GetWindow(h, 2)
    Loop
    FullClient D, r
    perRow = r(2) \ wide
    If perRow < 1 Then perRow = 1
    For i = 0 To n - 1
        m = Win32.SetWindowPos(list(i), 0, (i Mod perRow) * wide, r(3) - (i \ perRow + 1) * high, 0, 0, 21)
    Next
End Sub

' The first free place for one that is minimized now.
Private Sub IconPlace(ByVal D As MdiData, ByVal hWnd As LongLong, ByRef X As Long, ByRef Y As Long)
    Dim r(0 To 3) As Long, i As Long, k As Long, free As Boolean, h As LongLong, wide As Long, high As Long, perRow As Long, b(0 To 3) As Long
    wide = Win32.GetSystemMetrics(57): high = Win32.GetSystemMetrics(58)
    FullClient D, r
    perRow = r(2) \ wide
    If perRow < 1 Then perRow = 1
    Do
        X = (i Mod perRow) * wide: Y = r(3) - (i \ perRow + 1) * high
        free = True
        For k = 0 To D.Count - 1
            h = D.Kid(k).Window
            If h <> hWnd And D.Kid(k).State = 1 And Win32.IsWindowVisible(h) <> 0 Then
                Win32.GetWindowRect h, VarPtr(b(0))
                Win32.ScreenToClient D.Client, VarPtr(b(0))
                If b(0) < X + wide And b(0) + wide > X And b(1) < Y + high And b(1) + high > Y Then free = False
            End If
        Next
        i = i + 1
    Loop Until free
End Sub

' A maximized child: its client area is the whole of the client window. A: left, top, width, height.
Private Sub FullPlace(ByVal D As MdiData, ByVal hWnd As LongLong, A() As Long)
    Dim r As Long
    FullClient D, A
    r = Win32.AdjustWindowRectEx(VarPtr(A(0)), Win32.GetWindowLongPtrW(hWnd, -16) And &HFFCFFFFF^, 0, Win32.GetWindowLongPtrW(hWnd, -20))
    A(2) = A(2) - A(0): A(3) = A(3) - A(1)
End Sub

Private Sub FillClient(ByVal D As MdiData, ByVal hWnd As LongLong)
    Dim a(0 To 3) As Long, k As Long
    FullPlace D, hWnd, a
    k = Win32.SetWindowPos(hWnd, 0, a(0), a(1), a(2), a(3), 20)
End Sub

' ---------------------------------------------------------------- scroll bars

Private Sub AskBars(ByVal D As MdiData)
    Dim r As Long
    If D.HasBars And Not D.Waits Then D.Waits = True: r = Win32.PostMessageW(D.Client, WORK_OUT_BARS, 0, 0)
End Sub

' They show as much as a child sticks out, in units of 8 pixels. Once: what the first bar covers does not count for the second. (All as in Windows.)
Private Sub SetBars(ByVal D As MdiData, Optional ByVal Once As Boolean)
    Dim k As Long, h As LongLong, r(0 To 3) As Long, c(0 To 3) As Long, x0 As Long, y0 As Long, x1 As Long, y1 As Long, pass As Long, big As Boolean
    For k = 0 To D.Count - 1
        h = D.Kid(k).Window
        If D.Kid(k).State = 2 Then big = True
        If Win32.IsWindowVisible(h) <> 0 Then
            Win32.GetWindowRect h, VarPtr(r(0))
            Win32.ScreenToClient D.Client, VarPtr(r(0)): Win32.ScreenToClient D.Client, VarPtr(r(2))
            If r(0) < x0 Then x0 = r(0)
            If r(1) < y0 Then y0 = r(1)
            If r(2) > x1 Then x1 = r(2)
            If r(3) > y1 Then y1 = r(3)
        End If
    Next
    If big Then x0 = 0: y0 = 0: x1 = 0: y1 = 0
    If Not D.HasBars Then Exit Sub
    If Once Then
        D.Waits = True
        FullClient D, c
        PutBar D, 0, x0, x1, c(2), 8
        PutBar D, 1, y0, y1, c(3), 8
        D.Waits = False
        Exit Sub
    End If
    FullClient D, c
    If x0 = 0 And y0 = 0 And x1 <= c(2) And y1 <= c(3) Then PutBar D, 0, 0, 0, 1, 1: PutBar D, 1, 0, 0, 1, 1: Exit Sub      ' (all is seen without bars)
    For pass = 0 To 1                                                 ' (one bar takes room from the other)
        Win32.GetClientRect D.Client, VarPtr(c(0))
        PutBar D, 0, x0, x1, c(2), 8
        Win32.GetClientRect D.Client, VarPtr(c(0))
        PutBar D, 1, y0, y1, c(3), 8
    Next
End Sub

Private Sub PutBar(ByVal D As MdiData, ByVal Which As Long, ByVal First As Long, ByVal Last As Long, ByVal Page As Long, ByVal Unit As Long)
    Dim s(0 To 6) As Long, r As Long                                  ' SCROLLINFO
    s(0) = 28: s(1) = 7                                               ' SIF_RANGE, PAGE, POS
    If First < 0 Or Last > Page Then
        s(2) = -((Unit - 1 - First) \ Unit)
        s(3) = (Last + Unit - 1) \ Unit
        If s(3) < (Page - 1) \ Unit Then s(3) = (Page - 1) \ Unit
        s(4) = (Page + Unit - 1) \ Unit
    End If
    r = Win32.SetScrollInfo(D.Client, Which, VarPtr(s(0)), 1)
End Sub

Private Sub Scroll(ByVal D As MdiData, ByVal Which As Long, ByVal Code As Long, ByVal Place As Long)
    Dim s(0 To 6) As Long, pos As Long, h As LongLong, r(0 To 3) As Long, by As Long, q As Long
    s(0) = 28: s(1) = 31
    If Win32.GetScrollInfo(D.Client, Which, VarPtr(s(0))) = 0 Then Exit Sub
    pos = s(5)
    Select Case Code
    Case 0: pos = pos - 3                                             ' SB_LINEUP, SB_LINEDOWN, SB_PAGEUP, SB_PAGEDOWN
    Case 1: pos = pos + 3
    Case 2: pos = pos - s(4)
    Case 3: pos = pos + s(4)
    Case 4, 5: pos = s(6)                                             ' SB_THUMBPOSITION, SB_THUMBTRACK
    Case 6: pos = s(2)
    Case 7: pos = s(3)
    Case Else: AskBars D: Exit Sub                                    ' SB_ENDSCROLL
    End Select
    If pos > s(3) - s(4) + 1 Then pos = s(3) - s(4) + 1
    If pos < s(2) Then pos = s(2)
    by = (s(5) - pos) * 8
    If by = 0 Then Exit Sub
    s(1) = 4: s(5) = pos
    q = Win32.SetScrollInfo(D.Client, Which, VarPtr(s(0)), 1)
    D.Waits = True                                                    ' (these moves do not change the bars)
    h = Win32.GetWindow(D.Client, 5)
    Do Until h = 0
        Win32.GetWindowRect h, VarPtr(r(0))
        Win32.ScreenToClient D.Client, VarPtr(r(0))
        q = Win32.SetWindowPos(h, 0, r(0) + IIf(Which = 0, by, 0), r(1) + IIf(Which = 1, by, 0), 0, 0, 21)
        h = Win32.GetWindow(h, 2)
    Loop
    D.Waits = False
End Sub

' ---------------------------------------------------------------- the frame's menu and title

' WM_MDISETMENU: gives the menu that was there. The frame is not touched: the program calls DrawMenuBar after it.
Private Function TakeMenus(ByVal D As MdiData, ByVal Menu As LongLong, ByVal List As LongLong) As LongLong
    TakeMenus = MenuBars.GetMenu(D.Frame)
    If Menu <> 0 Then
        TakeOffBar D
        MenuBars.SwapMenu D.Frame, Menu
    End If
    If (Menu <> 0 Or List <> 0) And List <> D.ListMenu Then ClearList D: D.ListMenu = List: ListKids D
    BarNow D, True
End Function

Private Sub ClearList(ByVal D As MdiData)
    Dim i As Long, n As Long, r As Long
    If D.Listed > 0 Then n = MenuBars.GetMenuItemCount(D.ListMenu)
    For i = 1 To D.Listed
        If n - i >= 0 Then r = MenuBars.RemoveMenu(D.ListMenu, n - i, 1024)      ' MF_BYPOSITION
    Next
    D.Listed = 0
End Sub

' The visible children at the end of the list menu, under a line. They have the first numbers, then come the hidden ones.
Private Sub ListKids(ByVal D As MdiData)
    Dim i As Long, h As LongLong, n As Long
    If D.ListMenu = 0 Then ListIds D: Exit Sub
    For i = 0 To D.Count - 1
        If IsListed(D, D.Kid(i).Window) Then D.MoveKid i, n: n = n + 1
    Next
    ListIds D
    ClearList D
    If n > 0 Then PutItem D, "", 0, False, &H800
    For i = 0 To n - 1
        If i = LIST_LONGEST Then PutItem D, "&More Windows...", D.FirstId + i, False, 0: Exit For
        h = D.Kid(i).Window
        PutItem D, "&" & (i + 1) & " " & TextOf(h), D.FirstId + i, h = D.Active, 0
    Next
End Sub

' Without MDIS_ALLCHILDSTYLES a hidden one stays in the list.
Private Function IsListed(ByVal D As MdiData, ByVal hWnd As LongLong) As Boolean
    IsListed = (Win32.IsWindowVisible(hWnd) <> 0 Or Not D.TakesAll) And Win32.IsWindowEnabled(hWnd) <> 0
End Function

' A child has another text.
Private Sub TextTold(ByVal D As MdiData, ByVal hWnd As LongLong)
    Dim m(0 To 9) As LongLong, i As Long, s As String, r As Long
    If D.Active = hWnd Then TitleNow D
    For i = 0 To D.Listed - 2                                         ' (the line is no child)
        If i < LIST_LONGEST And D.Kid(i).Window = hWnd Then
            s = "&" & (i + 1) & " " & TextOf(hWnd)
            MemLong(VarPtr(m(0))) = 80: MemLong(VarPtr(m(0)) + 4) = &H40      ' MIIM_STRING
            m(7) = StrPtr(s)
            r = MenuBars.SetMenuItemInfoW(D.ListMenu, D.FirstId + i, 0, VarPtr(m(0)))
        End If
    Next
End Sub

' The active child is one of those that the list shows.
Private Sub InList(ByVal D As MdiData, ByVal hWnd As LongLong)
    Dim i As Long
    If D.ListMenu = 0 Then Exit Sub
    For i = LIST_LONGEST To D.Count - 1
        If D.Kid(i).Window = hWnd Then D.Swap i, LIST_LONGEST - 1: ListKids D: Exit Sub
    Next
End Sub

Private Sub PutItem(ByVal D As MdiData, ByVal Text As String, ByVal Id As Long, ByVal Checked As Boolean, ByVal Kind As Long)
    If InsertItem(D.ListMenu, MenuBars.GetMenuItemCount(D.ListMenu), Text, Id, IIf(Checked, 8, 0), Kind, 0, 0) Then D.Listed = D.Listed + 1
End Sub

Private Function InsertItem(ByVal Menu As LongLong, ByVal At As Long, ByVal Text As String, ByVal Id As Long, ByVal State As Long, _
        ByVal Kind As Long, _
        ByVal Under As LongLong, ByVal Picture As LongLong, Optional ByVal Data As LongLong) As Boolean
    Dim m(0 To 9) As LongLong, p As LongLong                          ' MENUITEMINFOW
    p = VarPtr(m(0))
    MemLong(p) = 80
    MemLong(p + 4) = IIf(Picture <> 0, &H1A7, &H147)                  ' MIIM_FTYPE, STATE, ID, SUBMENU; STRING, or BITMAP and DATA
    MemLong(p + 8) = Kind: MemLong(p + 12) = State: MemLong(p + 16) = Id
    m(3) = Under: m(6) = Data: m(9) = Picture
    m(7) = StrPtr(Text)
    InsertItem = MenuBars.InsertMenuItemW(Menu, At, 1, p) <> 0
End Function

' The check mark stands at the active child.
Private Sub CheckList(ByVal D As MdiData)
    Dim i As Long, r As Long
    If D.Listed = 0 Then Exit Sub
    For i = 0 To D.Count - 1
        If i < 100 Then r = MenuBars.CheckMenuItem(D.ListMenu, D.FirstId + i, IIf(D.Kid(i).Window = D.Active, 8, 0))
    Next
End Sub

' A maximized child has its icon and its buttons in the frame's menu bar and its text in the frame's title. Quiet: the frame is not touched.
Private Sub BarNow(ByVal D As MdiData, Optional ByVal Quiet As Boolean)
    Dim h As LongLong, m As LongLong, s As LongLong, n As Long, r As Long
    If D.Active <> 0 Then If Win32.IsZoomed(D.Active) <> 0 Then h = D.Active
    m = MenuBars.GetMenu(D.Frame)
    If h <> D.BarOf Or m <> D.Menu Then
        TakeOffBar D
        s = Win32.GetWindowLongPtrW(IIf(h <> 0, h, D.Client), -16)
        If h <> 0 And m <> 0 And (s And &H80000) <> 0 Then            ' WS_SYSMENU
            n = MenuBars.GetMenuItemCount(m)
            r = InsertItem(m, 0, "", 0, 0, 0, Captions.CaptionMenu(h), 1, h)                                ' HBMMENU_SYSTEM ...
            r = InsertItem(m, n + 1, "", &HF020&, 0, &H4100, 0, IIf((s And &H20000) <> 0, 3, 7))      ' MFT_RIGHTJUSTIFY; SC_MINIMIZE
            r = InsertItem(m, n + 2, "", &HF120&, 0, &H4100, 0, 2)                                    ' SC_RESTORE
            r = InsertItem(m, n + 3, "", &HF060&, 0, &H4100, 0, 5)                                    ' SC_CLOSE
            r = Win32.SetWindowLongPtrW(h, -16, Win32.GetWindowLongPtrW(h, -16) And Not &H80000) <> 0      ' (as Windows does it)
            D.BarOf = h: D.Menu = m
        End If
        If m <> 0 And Not Quiet Then r = MenuBars.DrawMenuBar(D.Frame)
    End If
    TitleNow D
End Sub

Private Sub TakeOffBar(ByVal D As MdiData)
    Dim i As Long, n As Long, r As Long
    If D.BarOf = 0 Then Exit Sub
    r = Win32.SetWindowLongPtrW(D.BarOf, -16, Win32.GetWindowLongPtrW(D.BarOf, -16) Or &H80000) <> 0      ' WS_SYSMENU
    n = MenuBars.GetMenuItemCount(D.Menu)
    If n > 3 Then
        For i = 1 To 3: r = MenuBars.RemoveMenu(D.Menu, n - i, 1024): Next
        r = MenuBars.RemoveMenu(D.Menu, 0, 1024)
    End If
    D.BarOf = 0: D.Menu = 0
End Sub

Private Sub TitleNow(ByVal D As MdiData)
    Dim s As String
    s = D.Title
    If D.Active <> 0 Then If Win32.IsZoomed(D.Active) <> 0 And TextOf(D.Active) <> "" Then s = s & " - [" & TextOf(D.Active) & "]"
    If s <> TextOf(D.Frame) Then Win32.DefWindowProcW D.Frame, 12, 0, StrPtr(s)      ' WM_SETTEXT
End Sub

' ---------------------------------------------------------------- the frame

Public Function DefFrameProcW(ByVal hWnd As LongPtr, ByVal hWndMDIClient As LongPtr, ByVal uMsg As Long, ByVal wParam As LongPtr, _
        ByVal lParam As LongPtr) As LongPtr
    Dim d As MdiData, r As Long
    Set d = DataOf(hWndMDIClient)
    If Not d Is Nothing Then
        Select Case uMsg
        Case 5                                                        ' WM_SIZE: the client fills the frame
            If wParam <> 1 Then r = Win32.SetWindowPos(hWndMDIClient, 0, 0, 0, lParam And 65535, (lParam \ 65536) And 65535, 20)
        Case 7: r = Win32.SetFocus(hWndMDIClient): Exit Function      ' WM_SETFOCUS
        Case 12                                                       ' WM_SETTEXT
            d.Title = TextAt(lParam)
            TitleNow d
            DefFrameProcW = 1
            Exit Function
        Case 134: If d.Active <> 0 Then Win32.SendMessageW d.Active, 134, wParam, 0      ' WM_NCACTIVATE
        Case 279                                                      ' WM_INITMENUPOPUP: the menu of the maximized child
            If d.BarOf <> 0 Then If wParam = Captions.CaptionMenu(d.BarOf) Then Exit Function      ' (that made it ready)
        Case 273: If lParam = 0 Then If Command(d, wParam And 65535) Then Exit Function      ' WM_COMMAND
        Case 288                                                      ' WM_MENUCHAR: Alt and - is for the child's own menu
            If (wParam And 65535) = 45 And d.Active <> 0 And (wParam And &H100000) = 0 Then
                If d.BarOf <> 0 Then DefFrameProcW = 131072: Exit Function      ' (MNC_EXECUTE: the first title)
                r = Win32.PostMessageW(d.Active, 274, &HF100&, 45)
                DefFrameProcW = 65536                                 ' MNC_CLOSE
                Exit Function
            End If
        End Select
    End If
    DefFrameProcW = Win32.DefWindowProcW(hWnd, uMsg, wParam, lParam)
End Function

Private Function TextAt(ByVal P As LongLong) As String
    Dim n As Long
    If P = 0 Then Exit Function
    Do While MemInteger(P + n * 2) <> 0: n = n + 1: Loop
    TextAt = Space$(n)
    If n > 0 Then MemCopy StrPtr(TextAt), P, n * 2
End Function

' A child of the list, or a command for the maximized one.
Private Function Command(ByVal D As MdiData, ByVal Id As Long) As Boolean
    If Id >= &HF000& Then
        If D.Active = 0 Then Exit Function
        If Win32.IsZoomed(D.Active) = 0 Then Exit Function
        Win32.SendMessageW D.Active, 274, Id, 0
        Command = True
    ElseIf D.FirstId > 0 And Id >= D.FirstId And Id < D.FirstId + D.Count Then
        Command = True
        If Id = D.FirstId + LIST_LONGEST Then ChooseKid D: Exit Function
        PickKid D, Id - D.FirstId
    End If
End Function

Private Sub PickKid(ByVal D As MdiData, ByVal At As Long)
    Dim h As LongLong
    h = D.Kid(At).Window
    MakeActive D, h
    If Win32.IsIconic(h) <> 0 Then Win32.SendMessageW h, 274, &HF120&, 0      ' WM_SYSCOMMAND, SC_RESTORE
End Sub

' More children than the list holds: all of them in a menu. (Windows shows a dialog.)
Private Sub ChooseKid(ByVal D As MdiData)
    Dim m As LongLong, i As Long, r As Long, p(0 To 1) As Long, h As LongLong
    m = MenuBars.CreatePopupMenu()
    For i = 0 To D.Count - 1
        h = D.Kid(i).Window
        If Win32.IsWindowVisible(h) <> 0 Then r = InsertItem(m, i, TextOf(h), i + 1, IIf(h = D.Active, 8, 0), 0, 0, 0)
    Next
    Win32.ClientToScreen D.Client, VarPtr(p(0))
    r = MenuBars.TrackPopupMenu(m, 384, p(0), p(1), 0, D.Frame, 0)    ' TPM_RETURNCMD, NONOTIFY
    i = MenuBars.DestroyMenu(m)
    If r > 0 Then PickKid D, r - 1
End Sub

' ---------------------------------------------------------------- the children

Public Function DefMDIChildProcW(ByVal hWnd As LongPtr, ByVal uMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
    Dim d As MdiData, k As MdiKid, r As Long, a(0 To 3) As Long
    Set d = DataOf(Win32.GetAncestor(hWnd, 1))
    If d Is Nothing Then DefMDIChildProcW = Win32.DefWindowProcW(hWnd, uMsg, wParam, lParam): Exit Function
    Set k = d.KidOf(hWnd)
    If k Is Nothing And (uMsg = 129 Or uMsg = 1) Then Set k = d.Add(hWnd): ListIds d
    If Not k Is Nothing Then
        Select Case uMsg
        Case 5: SizeTold d, k, wParam                                 ' WM_SIZE
        Case 3: AskBars d                                             ' WM_MOVE
        Case 7: If d.Active <> hWnd And Not d.IsBusy Then MakeActive d, hWnd      ' WM_SETFOCUS
        Case 16: Win32.SendMessageW d.Client, 545, hWnd, 0: Exit Function      ' WM_CLOSE: WM_MDIDESTROY
        Case 12                                                       ' WM_SETTEXT
            DefMDIChildProcW = Win32.DefWindowProcW(hWnd, uMsg, wParam, lParam)
            TextTold d, hWnd
            Exit Function
        Case 34                                                       ' WM_CHILDACTIVATE
            If Not d.IsBusy And d.Active <> hWnd Then MakeActive d, hWnd
        Case 36                                                       ' WM_GETMINMAXINFO
            DefMDIChildProcW = Win32.DefWindowProcW(hWnd, uMsg, wParam, lParam)
            FullPlace d, hWnd, a
            MemLong(lParam + 8) = a(2): MemLong(lParam + 12) = a(3): MemLong(lParam + 16) = a(0): MemLong(lParam + 20) = a(1)
            Exit Function
        Case 70: PlaceAsked d, k, lParam                              ' WM_WINDOWPOSCHANGING
        Case 130: KidGone d, hWnd                                     ' WM_NCDESTROY
        Case 128                                                      ' WM_SETICON: also in the frame's menu
            DefMDIChildProcW = Win32.DefWindowProcW(hWnd, uMsg, wParam, lParam)
            If d.BarOf = hWnd Then r = MenuBars.DrawMenuBar(d.Frame)
            Exit Function
        Case 134: k.IsLit = (wParam <> 0)                             ' WM_NCACTIVATE
        Case 274                                                      ' WM_SYSCOMMAND
            Select Case wParam And &HFFF0&
            Case &HF040&: Win32.SendMessageW d.Client, 548, hWnd, 0: Exit Function      ' SC_NEXTWINDOW, SC_PREVWINDOW
            Case &HF050&: Win32.SendMessageW d.Client, 548, hWnd, 1: Exit Function
            End Select
        End Select
    End If
    DefMDIChildProcW = Win32.DefWindowProcW(hWnd, uMsg, wParam, lParam)
End Function

Private Sub ListIds(ByVal D As MdiData)
    Dim i As Long, r As LongLong
    For i = 0 To D.Count - 1
        r = Win32.SetWindowLongPtrW(D.Kid(i).Window, -12, D.FirstId + i)
    Next
End Sub

Private Function StateOf(ByVal hWnd As LongLong) As Long
    Dim s As LongLong
    s = Win32.GetWindowLongPtrW(hWnd, -16)
    If (s And &H20000000) <> 0 Then StateOf = 1 Else If (s And &H1000000) <> 0 Then StateOf = 2
End Function

' P: the WINDOWPOS of one that gets another place. When it is being minimized it gets a free place at the bottom, when it is being restored or
' maximized it becomes the active one before that.
Private Sub PlaceAsked(ByVal D As MdiData, ByVal K As MdiKid, ByVal P As LongLong)
    Dim s As Long, x As Long, y As Long, a(0 To 3) As Long
    s = StateOf(K.Window)
    If s = K.State Then Exit Sub
    If s = 2 And D.HasBars Then PutBar D, 0, 0, 0, 1, 1: PutBar D, 1, 0, 0, 1, 1      ' (it covers all)
    If s = 1 Then
        If (MemLong(P + 32) And 2) <> 0 Then Exit Sub
        IconPlace D, K.Window, x, y
        MemLong(P + 16) = x: MemLong(P + 20) = y
    ElseIf Not D.IsBusy And D.Active <> K.Window Then
        MakeActive D, K.Window, True
        s = StateOf(K.Window)                                         ' (it may have taken over that it is maximized)
        MemLongLong(P + 8) = 0                                        ' HWND_TOP
        MemLong(P + 32) = MemLong(P + 32) And Not 4                   ' SWP_NOZORDER
        If s = 2 Then                                                 ' (the frame may have another menu bar now)
            FullPlace D, K.Window, a
            For s = 0 To 3: MemLong(P + 16 + s * 4) = a(s): Next
        End If
    End If
End Sub

' It is minimized, maximized or neither now.
Private Sub SizeTold(ByVal D As MdiData, ByVal K As MdiKid, ByVal State As LongLong)
    Dim was As Long, h As LongLong
    was = K.State
    K.State = StateOf(K.Window)
    If K.State = 2 And was <> 2 Then K.WasSmall = (was = 1)
    AskBars D
    If was = K.State Or D.IsBusy Then Exit Sub
    If K.State = 1 Then
        If D.Active = 0 Then
            MakeActive D, K.Window
        ElseIf K.Window = D.Active Or Win32.IsWindowVisible(D.Active) = 0 Then
            h = NextOf(D.Active, False)
            If h <> 0 Then MakeActive D, h
        End If
        If K.Window <> D.Active Then ToBack K.Window
    End If
    If K.State = 2 Then RestoreOthers D, K
    BarNow D
End Sub

' One is no longer maximized: it is as it was before, SW_SHOWMINNOACTIVE or SW_SHOWNOACTIVATE.
Private Sub Unzoom(ByVal K As MdiKid)
    Dim r As Long
    r = Win32.ShowWindow(K.Window, IIf(K.WasSmall, 7, 4))
    If K.WasSmall Then ToFront K.Window                               ' (it went to the back)
End Sub

' Only one child is maximized.
Private Sub RestoreOthers(ByVal D As MdiData, ByVal K As MdiKid)
    Dim i As Long
    D.IsBusy = True
    For i = 0 To D.Count - 1
        If D.Kid(i).State = 2 And Not D.Kid(i) Is K Then Unzoom D.Kid(i)
    Next
    ToFront K.Window
    D.IsBusy = False
End Sub

Private Sub KidGone(ByVal D As MdiData, ByVal hWnd As LongLong)
    Dim r As Long
    If D.BarOf = hWnd Then TakeOffBar D: r = MenuBars.DrawMenuBar(D.Frame)
    If D.Active = hWnd Then D.Active = 0: TitleNow D
    Captions.CaptionGone D.KidOf(hWnd)
    D.Remove hWnd
    ListKids D
    AskBars D
End Sub

' ---------------------------------------------------------------- keys

' Ctrl with F4, F6 and Tab. True (1) when the message was one of these.
Public Function TranslateMDISysAccel(ByVal hWndClient As LongPtr, ByVal lpMsg As LongPtr) As Long
    Dim d As MdiData, code As Long
    If MemLong(lpMsg + 8) <> 256 And MemLong(lpMsg + 8) <> 260 Then Exit Function      ' WM_KEYDOWN, WM_SYSKEYDOWN
    Set d = DataOf(hWndClient)
    If d Is Nothing Then Exit Function
    If d.Active = 0 Or Win32.GetKeyState(17) >= 0 Or Win32.GetKeyState(18) < 0 Then Exit Function
    Select Case MemLongLong(lpMsg + 16)
    Case 9, 117: code = IIf(Win32.GetKeyState(16) < 0, &HF050&, &HF040&)
    Case 115: code = &HF060&
    Case Else: Exit Function
    End Select
    Win32.SendMessageW d.Active, 274, code, MemLongLong(lpMsg + 16)
    TranslateMDISysAccel = 1
End Function

' For Captions.bas: what the client knows of a child, Nothing when it is no MDI child.
Public Function KidAt(ByVal hWnd As LongPtr) As MdiKid
    Dim d As MdiData
    Set d = DataOf(Win32.GetAncestor(hWnd, 1))
    If Not d Is Nothing Then Set KidAt = d.KidOf(hWnd)
End Function

Public Sub ActivateKid(ByVal hWnd As LongPtr)
    Dim d As MdiData
    Set d = DataOf(Win32.GetAncestor(hWnd, 1))
    If Not d Is Nothing Then If d.Active <> hWnd And CanBeActive(hWnd) Then MakeActive d, hWnd
End Sub
