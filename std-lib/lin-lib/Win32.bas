Attribute VB_Name = "Win32"
' The part of the Windows API that forms and controls are written against, over X11 (compiler/DESIGN.md "Forms on Linux"): the same names,
' parameters and meaning as in win-lib's module of this name. Windows are the work of XWindows, WinPos, XEvents and XServer.
Option Explicit

Private Const CARET_CLOCK As LongLong = 1431655765   ' the timer of the caret
Private PerThread mCaretWnd As LongLong
Private PerThread mCaretX As Long
Private PerThread mCaretY As Long
Private PerThread mCaretW As Long
Private PerThread mCaretH As Long
Private PerThread mCaretHides As Long       ' how often it was hidden
Private PerThread mCaretOn As Boolean       ' it stands on the sheet now

' ---------------------------------------------------------------- windows

Public Function RegisterClassExW(ByVal lpwcx As LongPtr) As Integer
    AddKind Utf16At(MemLongLong(lpwcx + 64)), MemLongLong(lpwcx + 8), MemLong(lpwcx + 4), MemLongLong(lpwcx + 40), MemLongLong(lpwcx + 48), MemLongLong(lpwcx + 32)
    RegisterClassExW = 1
End Function

Public Function CreateWindowExW(ByVal dwExStyle As Long, ByVal lpClassName As LongPtr, ByVal lpWindowName As LongPtr, ByVal dwStyle As Long, ByVal X As Long, _
    ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hWndParent As LongPtr, ByVal hMenu As LongPtr, ByVal hInstance As LongPtr, _
    ByVal lpParam As LongPtr) As LongPtr
    Dim m(0 To 11) As LongLong
    If (dwExStyle And 64) <> 0 And CaptionProc <> 0 Then                      ' WS_EX_MDICHILD
        m(0) = dwExStyle: m(1) = lpClassName: m(2) = lpWindowName: m(3) = dwStyle: m(4) = X: m(5) = Y: m(6) = nWidth: m(7) = nHeight
        m(10) = hInstance: m(11) = lpParam
        CreateWindowExW = CallProc(CaptionProc, hWndParent, CAPTION_MAKE, VarPtr(m(0)), 0)
        Exit Function
    End If
    CreateWindowExW = MakeWindow(dwExStyle, Utf16At(lpClassName), Utf16At(lpWindowName), dwStyle, X, Y, nWidth, nHeight, hWndParent, hMenu, hInstance, lpParam)
End Function

Public Function DestroyWindow(ByVal hWnd As LongPtr) As Long
    DestroyWindow = -CloseWindow(hWnd)
End Function

Public Function CallWindowProcW(ByVal lpPrevWndFunc As LongPtr, ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
    If lpPrevWndFunc <> 0 Then CallWindowProcW = CallProc(lpPrevWndFunc, hWnd, Msg, wParam, lParam)
End Function

Public Function DefWindowProcW(ByVal hWnd As LongPtr, ByVal uMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
    DefWindowProcW = PlainProc(hWnd, uMsg, wParam, lParam)
End Function

' nIndex: 0 the class's own, -4 the procedure, -8 the owner, -12 the number, -16 and -20 the styles, -21 the program's own.
Public Function SetWindowLongPtrW(ByVal hWnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
    Dim w As WinData, s(0 To 1) As Long
    Set w = WinOf(hWnd)
    If w Is Nothing Then Exit Function
    SetWindowLongPtrW = GetWindowLongPtrW(hWnd, nIndex)
    Select Case nIndex
    Case 0: w.Extra = dwNewLong
    Case -4: w.Proc = dwNewLong
    Case -8
        If w.IsTop And w.Host = 0 Then w.Owner = dwNewLong Else SetParent hWnd, dwNewLong
    Case -12: w.Id = dwNewLong
    Case -16, -20
        MemLong(VarPtr(s(0))) = MemLong(VarPtr(SetWindowLongPtrW)): s(1) = MemLong(VarPtr(dwNewLong))
        SendTo w, 124, nIndex, VarPtr(s(0))                               ' WM_STYLECHANGING
        If nIndex = -16 Then w.Style = s(1) And &HFFFFFFFF^ Else w.ExStyle = s(1) And &HFFFFFFFF^
        SetEdge w
        If w.Managed Then
            If w.Style <> 0 Then w.HasFrame = False
            Styles w
        End If
        SendTo w, 125, nIndex, VarPtr(s(0))                               ' WM_STYLECHANGED
    Case -21: w.User = dwNewLong
    End Select
End Function

Public Function GetWindowLongPtrW(ByVal hWnd As LongPtr, ByVal nIndex As Long) As LongPtr
    Dim w As WinData
    Set w = WinOf(hWnd)
    If w Is Nothing Then AskOwner AskLong, hWnd, nIndex, 0, 0, GetWindowLongPtrW: Exit Function
    Select Case nIndex
    Case 0: GetWindowLongPtrW = w.Extra
    Case -4: GetWindowLongPtrW = w.Proc
    Case -8: GetWindowLongPtrW = IIf(w.Host <> 0, w.Host, IIf(w.IsTop, w.Owner, w.Parent))
    Case -12: GetWindowLongPtrW = w.Id
    Case -16: GetWindowLongPtrW = w.Style
    Case -20: GetWindowLongPtrW = w.ExStyle
    Case -21: GetWindowLongPtrW = w.User
    End Select
End Function

Public Function SetPropW(ByVal hWnd As LongPtr, ByVal lpString As LongPtr, ByVal hData As LongPtr) As Long
    Dim w As WinData
    Set w = WinOf(hWnd)
    If w Is Nothing Then Exit Function
    w.Prop(Utf16At(lpString)) = hData
    SetPropW = 1
End Function

Public Function GetPropW(ByVal hWnd As LongPtr, ByVal lpString As LongPtr) As LongPtr
    Dim w As WinData
    Set w = WinOf(hWnd)
    If Not w Is Nothing Then GetPropW = w.Prop(Utf16At(lpString))
End Function

Public Function RemovePropW(ByVal hWnd As LongPtr, ByVal lpString As LongPtr) As LongPtr
    Dim w As WinData
    RemovePropW = GetPropW(hWnd, lpString)
    Set w = WinOf(hWnd)
    If Not w Is Nothing Then w.DropProp Utf16At(lpString)
End Function

Public Function ShowWindow(ByVal hWnd As LongPtr, ByVal nCmdShow As Long) As Long
    Dim w As WinData
    Set w = WinOf(hWnd)
    If Not w Is Nothing Then ShowWindow = -ShowAs(w, nCmdShow)
End Function

Public Function SetWindowPos(ByVal hWnd As LongPtr, ByVal hWndInsertAfter As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, _
    ByVal uFlags As Long) As Long
    Dim w As WinData
    Set w = WinOf(hWnd)
    If w Is Nothing Then Exit Function
    If (uFlags And 2) = 0 Then If X <> w.X Or Y <> w.Y Then w.IsPlaced = True          ' moved by the program: the window manager keeps it there
    SetWindowPos = -SetPos(w, hWndInsertAfter, X, Y, cx, cy, uFlags)
End Function

Public Function GetWindowRect(ByVal hWnd As LongPtr, ByVal lpRect As LongPtr) As Long
    Dim w As WinData, x As Long, y As Long, r As LongLong
    Set w = WinOf(hWnd)
    If w Is Nothing Then AskOwner AskRect, hWnd, lpRect, 0, 0, r: GetWindowRect = r: Exit Function
    ClientPlace w, x, y
    PutRect lpRect, x - w.InLeft, y - w.InTop, x - w.InLeft + w.W, y - w.InTop + w.H
    GetWindowRect = 1
End Function

Public Function GetClientRect(ByVal hWnd As LongPtr, ByVal lpRect As LongPtr) As Long
    Dim w As WinData
    Set w = WinOf(hWnd)
    If w Is Nothing Then Exit Function
    PutRect lpRect, 0, 0, w.ClientW, w.ClientH
    GetClientRect = 1
End Function

Private Sub PutRect(ByVal P As LongLong, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long)
    MemLong(P) = X1: MemLong(P + 4) = Y1: MemLong(P + 8) = X2: MemLong(P + 12) = Y2
End Sub

Public Function AdjustWindowRectEx(ByVal lpRect As LongPtr, ByVal dwStyle As Long, ByVal bMenu As Long, ByVal dwExStyle As Long) As Long
    Dim o(0 To 3) As Long
    Around Nothing, dwStyle And Not &H300000, dwExStyle, (dwStyle And &H40000000) = 0 And Not ((dwStyle And &H80000000) <> 0 And (dwExStyle And &H8000088) <> 0), o
    If bMenu <> 0 Then o(1) = o(1) + GetSystemMetrics(15)
    PutRect lpRect, MemLong(lpRect) - o(0), MemLong(lpRect + 4) - o(1), MemLong(lpRect + 8) + o(2), MemLong(lpRect + 12) + o(3)
    AdjustWindowRectEx = 1
End Function

Public Function SetWindowTextW(ByVal hWnd As LongPtr, ByVal lpString As LongPtr) As Long
    SetWindowTextW = SendMessageW(hWnd, 12, 0, lpString)
End Function

Public Function GetWindowTextLengthW(ByVal hWnd As LongPtr) As Long
    GetWindowTextLengthW = SendMessageW(hWnd, 14, 0, 0)
End Function

Public Function GetWindowTextW(ByVal hWnd As LongPtr, ByVal lpString As LongPtr, ByVal nMaxCount As Long) As Long
    GetWindowTextW = SendMessageW(hWnd, 13, nMaxCount, lpString)
End Function

Public Function EnableWindow(ByVal hWnd As LongPtr, ByVal bEnable As Long) As Long
    Dim w As WinData
    Set w = WinOf(hWnd)
    If Not w Is Nothing Then EnableWindow = -Allow(w, bEnable <> 0)
End Function

Public Function IsWindowEnabled(ByVal hWnd As LongPtr) As Long
    Dim w As WinData
    Set w = WinOf(hWnd)
    If Not w Is Nothing Then IsWindowEnabled = -((w.Style And &H8000000) = 0)
End Function

Public Function IsWindow(ByVal hWnd As LongPtr) As Long
    IsWindow = -Not WinOf(hWnd) Is Nothing
    If IsWindow = 0 Then IsWindow = -AskOwner(AskIs, hWnd)
End Function

Public Function IsWindowVisible(ByVal hWnd As LongPtr) As Long
    Dim w As WinData, r As LongLong
    Set w = WinOf(hWnd)
    If w Is Nothing Then Exit Function
    IsWindowVisible = -IsSeen(w)
    If IsWindowVisible = 0 Then Exit Function
    Set w = TopOf(w)
    If w.Host <> 0 Then AskOwner AskSeen, w.Host, 0, 0, 0, r: IsWindowVisible = r
End Function

Public Function IsIconic(ByVal hWnd As LongPtr) As Long
    If (GetWindowLongPtrW(hWnd, -16) And &H20000000) <> 0 Then IsIconic = 1
End Function

Public Function IsZoomed(ByVal hWnd As LongPtr) As Long
    If (GetWindowLongPtrW(hWnd, -16) And &H1000000) <> 0 Then IsZoomed = 1
End Function

Public Function GetParent(ByVal hWnd As LongPtr) As LongPtr
    Dim w As WinData
    Set w = WinOf(hWnd)
    If w Is Nothing Then AskOwner AskParent, hWnd, 0, 0, 0, GetParent: Exit Function
    If w.Host <> 0 Then GetParent = w.Host: Exit Function
    If Not w.IsTop Then GetParent = w.Parent Else If (w.Style And &H80000000) <> 0 Then GetParent = w.Owner
End Function

Public Function SetParent(ByVal hWndChild As LongPtr, ByVal hWndNewParent As LongPtr) As LongPtr
    Dim w As WinData, p As WinData, seen As Boolean
    Set w = WinOf(hWndChild): Set p = WinOf(hWndNewParent)
    If w Is Nothing Then Exit Function
    If w.Handle = 0 Or (w.IsTop And w.Host = 0) Then Exit Function
    If p Is Nothing Then
        If Not AskOwner(AskIs, hWndNewParent, 1) Then Exit Function
    ElseIf p Is w Or IsInside(w, p) Then
        Exit Function
    End If
    SetParent = GetParent(hWndChild)
    seen = w.IsShown
    If seen Then ShowAs w, 0
    LeaveHost w
    If SetParent <> hWndNewParent Then
        w.NewPlace = True
    End If
    TakeOut w
    If w.Host <> 0 Then AskOwner AskIs, w.Host, 2: w.Host = 0: XGuest w, False
    If p Is Nothing Then
        w.Parent = 0: w.Host = hWndNewParent
        XGuest w, True
        w.AtX = w.X: w.AtY = w.Y
    Else
        w.Parent = hWndNewParent
        w.AtX = w.X + p.InLeft - p.OutLeft: w.AtY = w.Y + p.InTop - p.OutTop
    End If
    PutAfter w, 0
    FitDcs TopOf(w)
    XLib.XReparentWindow Dpy, hWndChild, hWndNewParent, w.AtX, w.AtY
    SetPos w, 0, w.X, w.Y, 0, 0, 5
    If seen Then ShowAs w, 5
End Function

Public Function IsChild(ByVal hWndParent As LongPtr, ByVal hWnd As LongPtr) As Long
    Dim w As WinData, p As WinData
    Set w = WinOf(hWnd): Set p = WinOf(hWndParent)
    If w Is Nothing Then
        If Not p Is Nothing Then IsChild = -IsBelow(hWndParent, hWnd)
    ElseIf Not p Is Nothing Then
        IsChild = -IsInside(p, w)
    End If
End Function

Public Function GetAncestor(ByVal hWnd As LongPtr, ByVal gaFlags As Long) As LongPtr
    Dim w As WinData
    Set w = WinOf(hWnd)
    If w Is Nothing Then Exit Function
    If gaFlags = 1 Then GetAncestor = IIf(w.Host <> 0, w.Host, w.Parent): Exit Function
    Set w = TopOf(w)
    GetAncestor = w.Handle
    If w.Host <> 0 Then AskOwner AskTop, w.Host, 0, 0, 0, GetAncestor
End Function

' uCmd: 0 the first of its row, 1 the last, 2 the next, 3 the one before, 4 the owner, 5 the first child.
Public Function GetWindow(ByVal hWnd As LongPtr, ByVal uCmd As Long) As LongPtr
    Dim w As WinData, k As WinData
    Set w = WinOf(hWnd)
    If w Is Nothing Then Exit Function
    Select Case uCmd
    Case 0: Set k = ParentOf(w).FirstKid
    Case 1
        Set k = w
        Do Until k.NextKid Is Nothing: Set k = k.NextKid: Loop
    Case 2: Set k = w.NextKid
    Case 3: GetWindow = BeforeIt(w): Exit Function
    Case 4: GetWindow = w.Owner: Exit Function
    Case 5: Set k = w.FirstKid
    End Select
    If Not k Is Nothing Then GetWindow = k.Handle
End Function

' ---------------------------------------------------------------- messages

Public Function SendMessageW(ByVal hWnd As LongPtr, ByVal uMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
    Dim w As WinData
    Set w = WinOf(hWnd)
    If w Is Nothing Then AskOwner AskSend, hWnd, uMsg, wParam, lParam, SendMessageW Else SendMessageW = SendTo(w, uMsg, wParam, lParam)
End Function

Public Function PostMessageW(ByVal hWnd As LongPtr, ByVal uMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As Long
    PostMessageW = -Post(hWnd, uMsg, wParam, lParam)
End Function

Public Function PeekMessageW(ByVal lpMsg As LongPtr, ByVal hWnd As LongPtr, ByVal wMsgFilterMin As Long, ByVal wMsgFilterMax As Long, ByVal wRemoveMsg As Long) As Long
    PeekMessageW = -Take(lpMsg, hWnd, wMsgFilterMin, wMsgFilterMax, (wRemoveMsg And 1) <> 0)
End Function

Public Function WaitMessage() As Long
    WaitForMessage
    WaitMessage = 1
End Function

' (without handles: until something comes in, or the time is over)
Public Function MsgWaitForMultipleObjects(ByVal nCount As Long, ByVal pHandles As LongPtr, ByVal bWaitAll As Long, ByVal dwMilliseconds As Long, _
    ByVal dwWakeMask As Long) As Long
    WaitForNew dwMilliseconds, (dwWakeMask And 7) <> 0                    ' QS_INPUT
End Function

Public Function TranslateMessage(ByVal lpMsg As LongPtr) As Long
    TranslateMessage = -Characters(lpMsg)
End Function

Public Function DispatchMessageW(ByVal lpMsg As LongPtr) As LongPtr
    Dim w As WinData
    If MemLong(lpMsg + 8) = 275 And MemLongLong(lpMsg + 24) <> 0 Then     ' WM_TIMER with a procedure
        DispatchMessageW = CallProc(MemLongLong(lpMsg + 24), MemLongLong(lpMsg), 275, MemLongLong(lpMsg + 16), Clock())
        Exit Function
    End If
    Set w = WinOf(MemLongLong(lpMsg))
    If w Is Nothing Then
        AskOwner AskSend, MemLongLong(lpMsg), MemLong(lpMsg + 8), MemLongLong(lpMsg + 16), MemLongLong(lpMsg + 24), DispatchMessageW
        Exit Function
    End If
    If MemLong(lpMsg + 8) = 15 Then PaintFrame w: If w.Handle = 0 Then Exit Function
    DispatchMessageW = SendTo(w, MemLong(lpMsg + 8), MemLongLong(lpMsg + 16), MemLongLong(lpMsg + 24))
End Function

' The thread handles a message that another one sent and waits for: there are none here.
Public Function InSendMessage() As Long
End Function

Public Function GetMessageTime() As Long
    GetMessageTime = LastWhen()
End Function

Public Function SetTimer(ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr, ByVal uElapse As Long, ByVal lpTimerFunc As LongPtr) As LongPtr
    SetTimer = StartClock(hWnd, nIDEvent, uElapse, lpTimerFunc)
End Function

Public Function KillTimer(ByVal hWnd As LongPtr, ByVal uIDEvent As LongPtr) As Long
    KillTimer = -StopClock(hWnd, uIDEvent)
End Function

' ---------------------------------------------------------------- focus, keys, mouse

Public Function SetFocus(ByVal hWnd As LongPtr) As LongPtr
    SetFocus = FocusOn(hWnd)
End Function

Public Function GetFocus() As LongPtr
    GetFocus = FocusWnd
End Function

Public Function GetActiveWindow() As LongPtr
    GetActiveWindow = ActiveTop
End Function

Public Function SetActiveWindow(ByVal hWnd As LongPtr) As LongPtr
    Dim w As WinData
    SetActiveWindow = ActiveTop
    Set w = WinOf(hWnd)
    If Not w Is Nothing Then If w.IsTop And (w.Style And &H8000000) = 0 Then Activate w, False
End Function

Public Function GetKeyState(ByVal nVirtKey As Long) As Integer
    GetKeyState = KeyState(nVirtKey)
End Function

' (the table is memory with its number of entries before them: a control in another library can read it)
Public Function CreateAcceleratorTableW(ByVal paccel As LongPtr, ByVal cAccel As Long) As LongPtr
    CreateAcceleratorTableW = MemAlloc(8 + 6 * CLngLng(cAccel))
    MemLongLong(CreateAcceleratorTableW) = cAccel
    MemCopy CreateAcceleratorTableW + 8, paccel, 6 * CLngLng(cAccel)
End Function

Public Function CopyAcceleratorTableW(ByVal hAccelSrc As LongPtr, ByVal lpAccelDst As LongPtr, ByVal cAccelEntries As Long) As Long
    CopyAcceleratorTableW = MemLongLong(hAccelSrc)
    If CopyAcceleratorTableW > cAccelEntries Then CopyAcceleratorTableW = cAccelEntries
    MemCopy lpAccelDst, hAccelSrc + 8, 6 * CLngLng(CopyAcceleratorTableW)
End Function

Public Function DestroyAcceleratorTable(ByVal hAccel As LongPtr) As Long
    MemFree hAccel
    DestroyAcceleratorTable = 1
End Function

Public Function MapVirtualKeyW(ByVal uCode As Long, ByVal uMapType As Long) As Long
    MapVirtualKeyW = MapKey(uCode, uMapType)
End Function

Public Function GetCursorPos(ByVal lpPoint As LongPtr) As Long
    Dim r As LongLong, c As LongLong, x As Long, y As Long, wx As Long, wy As Long, s As Long
    XStart
    XLib.XQueryPointer Dpy, RootWnd, r, c, x, y, wx, wy, s
    MemLong(lpPoint) = x - OriginX: MemLong(lpPoint + 4) = y - OriginY
    GetCursorPos = 1
End Function

Public Function SetCursorPos(ByVal X As Long, ByVal Y As Long) As Long
    XStart
    XLib.XWarpPointer Dpy, 0, RootWnd, 0, 0, 0, 0, X + OriginX, Y + OriginY
    XLib.XFlush Dpy
    SetCursorPos = 1
End Function

Public Function ClientToScreen(ByVal hWnd As LongPtr, ByVal lpPoint As LongPtr) As Long
    Dim w As WinData, x As Long, y As Long
    Set w = WinOf(hWnd)
    If w Is Nothing Then Exit Function
    ClientPlace w, x, y
    MemLong(lpPoint) = MemLong(lpPoint) + x: MemLong(lpPoint + 4) = MemLong(lpPoint + 4) + y
    ClientToScreen = 1
End Function

Public Function ScreenToClient(ByVal hWnd As LongPtr, ByVal lpPoint As LongPtr) As Long
    Dim w As WinData, x As Long, y As Long
    Set w = WinOf(hWnd)
    If w Is Nothing Then Exit Function
    ClientPlace w, x, y
    MemLong(lpPoint) = MemLong(lpPoint) - x: MemLong(lpPoint + 4) = MemLong(lpPoint + 4) - y
    ScreenToClient = 1
End Function

' An input method's text (InputMethods.bas): the one in the making (8), or what came of it (&H800).
Public Function CompositionPart(ByVal What As Long) As String
    CompositionPart = InputMethods.PartOf(What)
End Function

Public Function CompositionCursor() As Long
    CompositionCursor = InputMethods.CaretInPart()
End Function

Public Sub CompositionAt(ByVal X As Long, ByVal Y As Long, ByVal Font As LongPtr)
    InputMethods.PlaceComposition X, Y, Font
End Sub

' Fingers and pens (Fingers.bas). A gesture's handle is its structure.
Public Function PointerIsTouch(ByVal Id As Long, ByRef IsPen As Boolean, ByRef Force As Single) As Boolean
    Fingers.AboutFinger Id, IsPen, Force
    PointerIsTouch = True
End Function

Public Function GetGestureInfo(ByVal hGestureInfo As LongPtr, ByVal pGestureInfo As LongPtr) As Long
    MemCopy pGestureInfo, hGestureInfo, 56
    GetGestureInfo = 1
End Function

Public Function CloseGestureInfoHandle(ByVal hGestureInfo As LongPtr) As Long
    CloseGestureInfoHandle = 1
End Function

Public Function SetGestureConfig(ByVal hWnd As LongPtr, ByVal dwReserved As Long, ByVal cIDs As Long, ByVal pGestureConfig As LongPtr, ByVal cbSize As Long) As Long
    SetGestureConfig = 1
End Function

Public Function WindowFromPoint(ByVal Point As LongLong) As LongPtr
    Dim w As WinData
    Set w = WindowAt(MemLong(VarPtr(Point)), MemLong(VarPtr(Point) + 4), Nothing)
    If Not w Is Nothing Then WindowFromPoint = w.Handle
End Function

Public Function SetCapture(ByVal hWnd As LongPtr) As LongPtr
    SetCapture = Capture(hWnd)
End Function

Public Function ReleaseCapture() As Long
    LetGo
    ReleaseCapture = 1
End Function

Public Function GetCapture() As LongPtr
    GetCapture = CaptureWnd
End Function

Public Function TrackMouseEvent(ByVal lpEventTrack As LongPtr) As Long
    WantLeave lpEventTrack
    TrackMouseEvent = 1
End Function

Public Function GetDoubleClickTime() As Long
    GetDoubleClickTime = 500
End Function

' IDI_APPLICATION, all that is asked for: a small window.
Public Function LoadCursorW(ByVal hInstance As LongPtr, ByVal lpCursorName As LongPtr) As LongPtr
    LoadCursorW = PointerNumbered(lpCursorName)
End Function

Public Function SetCursor(ByVal hCursor As LongPtr) As LongPtr
    SetCursor = Pointer(hCursor)
End Function

Public Function MessageBeep(ByVal uType As Long) As Long
    XStart
    XLib.XBell Dpy, 0
    MessageBeep = 1
End Function

' ---------------------------------------------------------------- painting

Public Function InvalidateRect(ByVal hWnd As LongPtr, ByVal lpRect As LongPtr, ByVal bErase As Long) As Long
    Dim w As WinData
    Set w = WinOf(hWnd)
    If Not w Is Nothing Then SpoilRect w, lpRect, bErase <> 0
    InvalidateRect = 1
End Function

' Only for RDW_INVALIDATE, RDW_ERASE and RDW_ALLCHILDREN together, and for RDW_VALIDATE with RDW_ALLCHILDREN.
Public Function RedrawWindow(ByVal hWnd As LongPtr, ByVal lprcUpdate As LongPtr, ByVal hrgnUpdate As LongPtr, ByVal flags As Long) As Long
    Dim w As WinData
    Set w = WinOf(hWnd)
    Dim r() As Long, i As Long
    RedrawWindow = 1
    If w Is Nothing Then Exit Function
    If hrgnUpdate <> 0 Then
        For i = 0 To Gdi.GdiRegionRects(hrgnUpdate, r) - 1
            SpoilRect w, VarPtr(r(i * 4)), True, True
        Next
    ElseIf (flags And 8) <> 0 Then
        Unspoil w
    Else
        SpoilRect w, lprcUpdate, True, True
        If (flags And 1024) <> 0 And w.IsShown Then w.DirtyFrame = True: PaintsWait = True      ' RDW_FRAME
    End If
End Function

' (What was covered is painted again by the caller: FormData.ShapeWindow.)
Public Function SetWindowRgn(ByVal hWnd As LongPtr, ByVal hRgn As LongPtr, ByVal bRedraw As Long) As Long
    Dim w As WinData, r() As Long, i As Long
    Set w = WinOf(hWnd)
    If w Is Nothing Then Exit Function
    SetWindowRgn = 1
    Set w.Shape = Nothing
    If hRgn <> 0 Then
        Set w.Shape = New RectList
        For i = 0 To Gdi.GdiRegionRects(hRgn, r) - 1
            w.Shape.Append r(i * 4), r(i * 4 + 1), r(i * 4 + 2), r(i * 4 + 3)
        Next
        DeleteObject hRgn
    End If
    MouseCheck = True
    FitDcs TopOf(w)
    If w.Host <> 0 Then
        ' (what it covers now may have been drawn before)
        If w.Todo Is Nothing Then Set w.Todo = New RectList
        w.Todo.Add 0, 0, w.AtW, w.AtH
    End If
    If bRedraw <> 0 Then SpoilRect w, 0, True, True
End Function

Public Function RegisterWindowMessageW(ByVal lpString As LongPtr) As Long
    RegisterWindowMessageW = &HC0DE&                                         ' (the one that there is: UbeShape)
End Function

Public Function CreateRectRgn(ByVal x1 As Long, ByVal y1 As Long, ByVal x2 As Long, ByVal y2 As Long) As LongPtr
    CreateRectRgn = Gdi.CreateRectRgn(x1, y1, x2, y2)
End Function

Public Function CombineRgn(ByVal hrgnDst As LongPtr, ByVal hrgnSrc1 As LongPtr, ByVal hrgnSrc2 As LongPtr, ByVal iMode As Long) As Long
    CombineRgn = Gdi.CombineRgn(hrgnDst, hrgnSrc1, hrgnSrc2, iMode)
End Function

Public Function SelectClipRgn(ByVal hdc As LongPtr, ByVal hrgn As LongPtr) As Long
    SelectClipRgn = Gdi.SelectClipRgn(hdc, hrgn)
End Function

Public Function UpdateWindow(ByVal hWnd As LongPtr) As Long
    Dim w As WinData
    Set w = WinOf(hWnd)
    If Not w Is Nothing Then PaintNow w
    UpdateWindow = 1
End Function

' A PAINTSTRUCT: the context, 8 whether the background is still to be drawn, 12 the rectangle.
Public Function BeginPaint(ByVal hWnd As LongPtr, ByVal lpPaint As LongPtr) As LongPtr
    Dim w As WinData, a As RectList, dc As LongLong, back As Boolean, x As Long, y As Long, r(0 To 3) As Long
    Set w = WinOf(hWnd)
    If w Is Nothing Then Exit Function
    HideCaret hWnd
    PaintFrame w
    Set a = ToPaint(w)
    If a Is Nothing Then Set a = New RectList
    back = w.DirtyBack
    If Not w.Dirty Is Nothing Then w.Dirty.Clear
    w.DirtyBack = False
    dc = OpenDc(w, PART_CLIENT)
    SetArea dc, w, PART_CLIENT, a
    If back Then back = SendTo(w, 20, dc, 0) = 0                          ' WM_ERASEBKGND
    PlaceOn w, x, y
    a.Bounds r
    x = x + w.InLeft: y = y + w.InTop
    If a.Count = 0 Then x = 0: y = 0
    MemLongLong(lpPaint) = dc
    MemLong(lpPaint + 8) = -back
    PutRect lpPaint + 12, r(0) - x, r(1) - y, r(2) - x, r(3) - y
    BeginPaint = dc
End Function

Public Function EndPaint(ByVal hWnd As LongPtr, ByVal lpPaint As LongPtr) As Long
    Dim w As WinData
    ReleaseDC hWnd, MemLongLong(lpPaint)
    Set w = WinOf(hWnd)
    If Not w Is Nothing Then If w.OwnDc <> 0 Then SetArea w.OwnDc, w, PART_CLIENT, AreaOf(w, PART_CLIENT)
    ShowCaret hWnd
    EndPaint = 1
End Function

Public Function GetUpdateRect(ByVal hWnd As LongPtr, ByVal lpRect As LongPtr, ByVal bErase As Long) As Long
    Dim w As WinData, a As RectList, r(0 To 3) As Long, x As Long, y As Long
    Set w = WinOf(hWnd)
    If w Is Nothing Then Exit Function
    Set a = ToPaint(w)
    If Not a Is Nothing Then a.Bounds r: PlaceOn w, x, y: x = x + w.InLeft: y = y + w.InTop: GetUpdateRect = 1
    If lpRect <> 0 Then PutRect lpRect, r(0) - x, r(1) - y, r(2) - x, r(3) - y
End Function

Public Function ValidateRect(ByVal hWnd As LongPtr, ByVal lpRect As LongPtr) As Long
    Dim w As WinData
    Set w = WinOf(hWnd)
    If w Is Nothing Then Exit Function
    If w.Dirty Is Nothing Then Exit Function
    If lpRect = 0 Then w.Dirty.Clear Else w.Dirty.Remove MemLong(lpRect), MemLong(lpRect + 4), MemLong(lpRect + 8), MemLong(lpRect + 12)
    ValidateRect = 1
End Function

Public Function GetDC(ByVal hWnd As LongPtr) As LongPtr
    Dim w As WinData
    If hWnd = 0 Then
        XTry
        GetDC = Gdi.CreateCompatibleDC(0)
        Exit Function
    End If
    Set w = WinOf(hWnd)
    If Not w Is Nothing Then GetDC = OpenDc(w, PART_CLIENT)
End Function

Public Function GetWindowDC(ByVal hWnd As LongPtr) As LongPtr
    Dim w As WinData
    Set w = WinOf(hWnd)
    If Not w Is Nothing Then GetWindowDC = OpenDc(w, PART_FRAME)
End Function

Public Function ReleaseDC(ByVal hWnd As LongPtr, ByVal hDC As LongPtr) As Long
    If hWnd = 0 Then Gdi.DeleteDC hDC Else CloseDc hDC
    ReleaseDC = 1
End Function

' The whole window is painted anew on a picture of its own, so nothing that covers it is in the way.
Public Function PrintWindow(ByVal hWnd As LongPtr, ByVal hDC As LongPtr, ByVal nFlags As Long) As Long
    Dim w As WinData, sheet As LongLong, bits As LongLong, sw As Long, sh As Long, a As RectList, dc As LongLong, old As LongLong, x As Long, y As Long
    Dim ol As Long, ot As Long, image As LongLong
    Set w = WinOf(hWnd)
    If w Is Nothing Then Exit Function
    DrawLock
    sheet = w.Sheet: bits = w.Bits: sw = w.SheetW: sh = w.SheetH: image = w.Image
    w.Sheet = 0: w.Image = 0
    w.IsAlone = True
    FitSheet w, w.W, w.H
    FitDcs TopOf(w)
    Set a = New RectList
    a.Add 0, 0, w.W, w.H
    Spoil w, a, True
    PaintNow w
    If w.Handle <> 0 Then PrintGuests w
    If w.Handle <> 0 Then
        dc = Gdi.CreateCompatibleDC(0)
        old = Gdi.SelectObject(dc, w.Sheet)
        If (nFlags And 1) <> 0 Then x = w.InLeft - w.OutLeft: y = w.InTop - w.OutTop
        Gdi.BitBlt hDC, 0, 0, IIf((nFlags And 1) <> 0, w.ClientW, w.W), IIf((nFlags And 1) <> 0, w.ClientH, w.H), dc, x, y, &HCC0020
        Gdi.SelectObject dc, old
        Gdi.DeleteDC dc
        DropSheet w
        w.IsAlone = False
        w.Sheet = sheet: w.Bits = bits: w.SheetW = sw: w.SheetH = sh: w.Image = image
        FitDcs TopOf(w)
        SpoilRect w, 0, True
        PrintWindow = 1
    End If
    DrawUnlock
End Function

' Only DWMWA_CLOAK: the window is shown to the program, but not on the screen.
Public Function DwmSetWindowAttribute(ByVal hWnd As LongPtr, ByVal dwAttribute As Long, ByVal pvAttribute As LongPtr, ByVal cbAttribute As Long) As Long
    Dim w As WinData
    Set w = WinOf(hWnd)
    If w Is Nothing Or dwAttribute <> 13 Then Exit Function
    w.Cloaked = MemLong(pvAttribute) <> 0
    XPlace w, 7, False
End Function

' How the drag outline is seen through: X has nothing like it without a compositing manager, so its color is made lighter.
Public Function SetLayeredWindowAttributes(ByVal hWnd As LongPtr, ByVal crKey As Long, ByVal bAlpha As Byte, ByVal dwFlags As Long) As Long
    Dim w As WinData
    Set w = WinOf(hWnd)
    If w Is Nothing Then Exit Function
    XGlass w, bAlpha
    SetLayeredWindowAttributes = 1
End Function

' ---------------------------------------------------------------- the names of the kinds of window for controls; a program carries those it asks for

Public Function ButtonClass() As String
    ButtonClass = KindOf("BUTTON", AddressOf Buttons.ButtonProc, 139)     ' CS_VREDRAW, CS_HREDRAW, CS_DBLCLKS, CS_PARENTDC
End Function

Public Function EditClass() As String
    EditClass = KindOf("EDIT", AddressOf EditBox.EditProc, 136, 32513)
End Function

Public Function ListClass() As String
    ListClass = KindOf("LISTBOX", AddressOf ListBoxes.ListProc, 8)
End Function

Public Function ComboClass() As String
    ListClass
    EditClass
    KindOf "ComboLBox", AddressOf ListBoxes.ListProc, 2056                    ' CS_SAVEBITS, CS_DBLCLKS
    ComboClass = KindOf("COMBOBOX", AddressOf ComboBoxes.ComboProc, 139)
End Function

Public Function ScrollClass() As String
    ScrollClass = KindOf("SCROLLBAR", AddressOf ScrollBars.ScrollProc, 139)
End Function

' SS_BLACKRECT is all it can.
Public Function StaticClass() As String
    StaticClass = KindOf("STATIC", AddressOf PlainProc, 0, 32512, Gdi.GetStockObject(4))
End Function

Public Function MdiClass() As String
    WinParts.CaptionStart
    MdiClass = KindOf("MDIClient", AddressOf MdiClient.MdiProc, 0, 32512, 13)       ' COLOR_APPWORKSPACE + 1
End Function

Public Function TipClass() As String
    TipClass = KindOf("tooltips_class32", AddressOf ToolTips.TipProc, 0)
End Function

Private Function KindOf(ByVal Name As String, ByVal Proc As LongLong, ByVal Style As Long, Optional ByVal Pointer As Long = 32512, Optional ByVal Brush As LongLong) As String
    AddKind Name, Proc, Style, LoadCursorW(0, Pointer), Brush
    KindOf = Name
End Function

' ScrollWindowEx for the whole client area or lpRect in it: what is uncovered has to be painted (Flags 2: SW_INVALIDATE, 1: the children move too).
Public Function ScrollWindowEx(ByVal hWnd As LongPtr, ByVal dx As Long, ByVal dy As Long, ByVal lpRect As LongPtr, ByVal lpClip As LongPtr, _
    ByVal hrgnUpdate As LongPtr, ByVal lprcUpdate As LongPtr, ByVal Flags As Long) As Long
    Dim w As WinData, area As RectList, moved As RectList, x As Long, y As Long, sheet As WinData, k As WinData
    Set w = WinOf(hWnd)
    If w Is Nothing Then Exit Function
    HideCaret hWnd
    Set area = AreaOf(w, IIf((Flags And 1) <> 0, PART_INSIDE, PART_CLIENT))
    Set sheet = PlaceOn(w, x, y)
    x = x + w.InLeft: y = y + w.InTop
    If lpRect <> 0 Then area.Keep x + MemLong(lpRect), y + MemLong(lpRect + 4), x + MemLong(lpRect + 8), y + MemLong(lpRect + 12)
    If lpClip <> 0 Then area.Keep x + MemLong(lpClip), y + MemLong(lpClip + 4), x + MemLong(lpClip + 8), y + MemLong(lpClip + 12)
    Set moved = New RectList
    moved.CopyOf area
    moved.Shift dx, dy
    moved.KeepList area
    moved.Shift -dx, -dy
    MoveBits sheet, moved, dx, dy
    ' what still had to be painted moves along
    If Not w.Dirty Is Nothing Then
        If w.Dirty.Count > 0 Then
            Dim d As RectList
            Set d = New RectList
            d.CopyOf w.Dirty
            d.Shift dx, dy
            w.Dirty.AddList d
        End If
    End If
    moved.Shift dx, dy
    area.RemoveList moved
    If (Flags And 2) <> 0 Then
        area.Shift -x, -y
        If area.Count > 0 Then AddDirty w, area, (Flags And 4) <> 0
    End If
    If (Flags And 1) <> 0 Then
        Set k = w.FirstKid
        Do Until k Is Nothing
            SetPos k, 0, k.X + dx, k.Y + dy, 0, 0, 29 Or 1024
            Set k = k.NextKid
        Loop
    End If
    ShowCaret hWnd
    ScrollWindowEx = 2
End Function

' ---------------------------------------------------------------- the caret

Public Function CreateCaret(ByVal hWnd As LongPtr, ByVal hBitmap As LongPtr, ByVal nWidth As Long, ByVal nHeight As Long) As Long
    DestroyCaret
    mCaretWnd = hWnd
    mCaretW = IIf(nWidth < 1, 1, nWidth): mCaretH = nHeight
    mCaretX = 0: mCaretY = 0
    mCaretHides = 1
    CreateCaret = 1
End Function

Public Function DestroyCaret() As Long
    If mCaretWnd = 0 Then Exit Function
    PutCaret False
    If mCaretHides = 0 Then StopClock mCaretWnd, CARET_CLOCK
    mCaretWnd = 0
    DestroyCaret = 1
End Function

Public Function SetCaretPos(ByVal X As Long, ByVal Y As Long) As Long
    If X = mCaretX And Y = mCaretY Then SetCaretPos = 1: Exit Function
    PutCaret False
    mCaretX = X: mCaretY = Y
    If mCaretWnd <> 0 And mCaretHides = 0 Then PutCaret True: StartClock mCaretWnd, CARET_CLOCK, 530, AddressOf CaretTurn
    SetCaretPos = 1
End Function

Public Function GetCaretPos(ByVal lpPoint As LongPtr) As Long
    MemLong(lpPoint) = mCaretX: MemLong(lpPoint + 4) = mCaretY
    GetCaretPos = 1
End Function

Public Function ShowCaret(ByVal hWnd As LongPtr) As Long
    If mCaretWnd = 0 Or (hWnd <> 0 And hWnd <> mCaretWnd) Or mCaretHides = 0 Then Exit Function
    mCaretHides = mCaretHides - 1
    If mCaretHides = 0 Then PutCaret True: StartClock mCaretWnd, CARET_CLOCK, 530, AddressOf CaretTurn
    ShowCaret = 1
End Function

Public Function HideCaret(ByVal hWnd As LongPtr) As Long
    If mCaretWnd = 0 Or (hWnd <> 0 And hWnd <> mCaretWnd) Then Exit Function
    If mCaretHides = 0 Then PutCaret False: StopClock mCaretWnd, CARET_CLOCK
    mCaretHides = mCaretHides + 1
    HideCaret = 1
End Function

Public Function GetCaretBlinkTime() As Long
    GetCaretBlinkTime = 530
End Function

Private Sub CaretTurn(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal Id As LongPtr, ByVal When As Long)
    PutCaret Not mCaretOn
End Sub

' The caret turns the colors under it round; the same again brings them back.
Private Sub PutCaret(ByVal IsOn As Boolean)
    Dim dc As LongLong
    If mCaretOn = IsOn Then Exit Sub
    mCaretOn = IsOn
    If WinOf(mCaretWnd) Is Nothing Then Exit Sub
    dc = Gdi.GdiWindowDc(BlankBitmap(), 0, 0, 0, 0)
    SetArea dc, WinOf(mCaretWnd), PART_CLIENT, AreaOf(WinOf(mCaretWnd), PART_CLIENT)
    Gdi.BitBlt dc, mCaretX, mCaretY, mCaretW, mCaretH, 0, 0, 0, &H550009      ' DSTINVERT
    Gdi.DeleteDC dc
End Sub

' ---------------------------------------------------------------- the system

Public Function GetSystemMetrics(ByVal nIndex As Long) As Long
    Dim a As Long, b As Long, c As Long, r(0 To 3) As Long
    XStart
    Select Case nIndex
    Case 0, 16: GetSystemMetrics = ScreenWide(): Exit Function
    Case 1: GetSystemMetrics = ScreenHigh(): Exit Function
    Case 76, 77: AllScreens r: GetSystemMetrics = r(nIndex - 76): Exit Function
    Case 78, 79: AllScreens r: GetSystemMetrics = r(nIndex - 76) - r(nIndex - 78): Exit Function
    Case 17: WorkArea r: GetSystemMetrics = r(3) - r(1) - GetSystemMetrics(4): Exit Function
    Case 59: GetSystemMetrics = GetSystemMetrics(78) + 20: Exit Function
    Case 60: GetSystemMetrics = GetSystemMetrics(79) + 20: Exit Function
    Case 61: WorkArea r: GetSystemMetrics = r(2) - r(0): Exit Function
    Case 62: WorkArea r: GetSystemMetrics = r(3) - r(1): Exit Function
    ' the same at every resolution
    Case 80: GetSystemMetrics = ScreenCount(): Exit Function
    Case 5, 6, 19, 75, 81, 82, 83, 84: GetSystemMetrics = 1: Exit Function
    Case 7, 8: GetSystemMetrics = 3: Exit Function
    Case 36, 37, 68, 69: GetSystemMetrics = 4: Exit Function
    Case 43: GetSystemMetrics = 5: Exit Function
    Case 45, 46: GetSystemMetrics = 2: Exit Function
    Case 47, 57: GetSystemMetrics = 160: Exit Function
    Case 48, 58: GetSystemMetrics = 28: Exit Function
    ' what they are at 96, 144 and 192 dots per inch
    Case 2, 3, 9, 10, 20, 21: a = 17: b = 26: c = 34
    Case 4, 51: a = 23: b = 34: c = 45
    Case 11, 12: a = 32: b = 48: c = 64
    Case 13, 14: GetSystemMetrics = IIf(ScreenDots < 144, 32, IIf(ScreenDots < 192, 48, 64)): Exit Function
    Case 15: a = 20: b = 30: c = 39
    Case 28, 34: a = 136: b = 198: c = 258
    Case 29, 35: a = 39: b = 56: c = 71
    Case 30: a = 36: b = 54: c = 72
    Case 31, 52, 53: a = 22: b = 33: c = 44
    Case 32, 33: GetSystemMetrics = IIf(ScreenDots < 144, 4, 5): Exit Function
    Case 38: a = 120: b = 180: c = 240
    Case 39: a = 75: b = 113: c = 150
    Case 49, 50: a = 16: b = 24: c = 32
    Case 54, 55: a = 19: b = 29: c = 38
    Case 71, 72: a = 15: b = 25: c = 31
    Case 92: a = 4: b = 6: c = 8
    End Select
    If ScreenDots <= 144 Then
        GetSystemMetrics = Int(a + (b - a) * (ScreenDots - 96) / 48 + 0.5)
    Else
        GetSystemMetrics = Int(b + (c - b) * (ScreenDots - 144) / 48 + 0.5)
    End If
End Function

Public Function SystemParametersInfoW(ByVal uiAction As Long, ByVal uiParam As Long, ByVal pvParam As LongPtr, ByVal fWinIni As Long) As Long
    Dim r(0 To 3) As Long
    XStart
    Select Case uiAction
    Case 48: WorkArea r: PutRect pvParam, r(0), r(1), r(2), r(3)           ' SPI_GETWORKAREA
    Case 104: MemLong(pvParam) = 3                                        ' SPI_GETWHEELSCROLLLINES
    Case 106: MemLong(pvParam) = 400                                      ' SPI_GETMENUSHOWDELAY
    Case 108: MemLong(pvParam) = 3                                        ' SPI_GETWHEELSCROLLCHARS
    Case Else: Exit Function
    End Select
    SystemParametersInfoW = 1
End Function

Public Function SetProcessDPIAware() As Long
    SetProcessDPIAware = 1
End Function

Public Function GetCurrentThreadId() As Long
    GetCurrentThreadId = SysThreadId()
End Function

Public Sub InitCommonControls()
End Sub

Public Function GetDeviceCaps(ByVal hDC As LongPtr, ByVal index As Long) As Long
    XTry
    GetDeviceCaps = Gdi.GetDeviceCaps(hDC, index)
End Function

Public Function DestroyIcon(ByVal hIcon As LongPtr) As Long
    DropPointer hIcon
    DestroyIcon = Gdi.DestroyIcon(hIcon)
End Function

' A text with a zero at its end.
Public Function Utf16At(ByVal P As LongLong) As String
    Dim n As LongLong
    If P = 0 Then Exit Function
    Do While MemInteger(P + n * 2) <> 0: n = n + 1: Loop
    Utf16At = Space$(n)
    If n > 0 Then MemCopy StrPtr(Utf16At), P, n * 2
End Function

Public Sub PostQuitMessage(ByVal nExitCode As Long)
    PostQuit nExitCode
End Sub

Public Function SetScrollInfo(ByVal hWnd As LongPtr, ByVal nBar As Long, ByVal lpsi As LongPtr, ByVal redraw As Long) As Long
    SetScrollInfo = Frames.FrameSetInfo(hWnd, nBar, lpsi, redraw)
End Function

Public Function GetScrollInfo(ByVal hWnd As LongPtr, ByVal nBar As Long, ByVal lpsi As LongPtr) As Long
    GetScrollInfo = Frames.FrameGetInfo(hWnd, nBar, lpsi)
End Function

' ---------------------------------------------------------------- done by the other parts

Public Function DefFrameProcW(ByVal hWnd As LongPtr, ByVal hWndMDIClient As LongPtr, ByVal uMsg As Long, ByVal wParam As LongPtr, _
    ByVal lParam As LongPtr) As LongPtr
    DefFrameProcW = MdiClient.DefFrameProcW(hWnd, hWndMDIClient, uMsg, wParam, lParam)
End Function

Public Function DefMDIChildProcW(ByVal hWnd As LongPtr, ByVal uMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
    DefMDIChildProcW = MdiClient.DefMDIChildProcW(hWnd, uMsg, wParam, lParam)
End Function

Public Function TranslateMDISysAccel(ByVal hWndClient As LongPtr, ByVal lpMsg As LongPtr) As Long
    TranslateMDISysAccel = MdiClient.TranslateMDISysAccel(hWndClient, lpMsg)
End Function

Public Function FillRect(ByVal hDC As LongPtr, ByVal lprc As LongPtr, ByVal hbr As LongPtr) As Long
    FillRect = Gdi.FillRect(hDC, lprc, hbr)
End Function

Public Function DrawEdge(ByVal hDC As LongPtr, ByVal qrc As LongPtr, ByVal edge As Long, ByVal grfFlags As Long) As Long
    DrawEdge = Gdi.DrawEdge(hDC, qrc, edge, grfFlags)
End Function

Public Function FrameRect(ByVal hDC As LongPtr, ByVal lprc As LongPtr, ByVal hbr As LongPtr) As Long
    FrameRect = Gdi.FrameRect(hDC, lprc, hbr)
End Function

Public Function DrawTextW(ByVal hDC As LongPtr, ByVal lpchText As LongPtr, ByVal cchText As Long, ByVal lprc As LongPtr, ByVal format As Long) As Long
    DrawTextW = GdiText.DrawTextW(hDC, lpchText, cchText, lprc, format)
End Function

Public Function DrawFocusRect(ByVal hDC As LongPtr, ByVal lprc As LongPtr) As Long
    DrawFocusRect = Gdi.DrawFocusRect(hDC, lprc)
End Function

Public Function CreateMenu() As LongPtr
    WinParts.BarStart
    CreateMenu = MenuBars.CreateMenu()
End Function

Public Function CreatePopupMenu() As LongPtr
    WinParts.BarStart
    CreatePopupMenu = MenuBars.CreatePopupMenu()
End Function

Public Function DestroyMenu(ByVal hMenu As LongPtr) As Long
    DestroyMenu = MenuBars.DestroyMenu(hMenu)
End Function

Public Function GetMenu(ByVal hWnd As LongPtr) As LongPtr
    GetMenu = MenuBars.GetMenu(hWnd)
End Function

Public Function SetMenu(ByVal hWnd As LongPtr, ByVal hMenu As LongPtr) As Long
    SetMenu = MenuBars.SetMenu(hWnd, hMenu)
End Function

Public Function DrawMenuBar(ByVal hWnd As LongPtr) As Long
    DrawMenuBar = MenuBars.DrawMenuBar(hWnd)
End Function

Public Function GetSubMenu(ByVal hMenu As LongPtr, ByVal nPos As Long) As LongPtr
    GetSubMenu = MenuBars.GetSubMenu(hMenu, nPos)
End Function

Public Function GetMenuItemCount(ByVal hMenu As LongPtr) As Long
    GetMenuItemCount = MenuBars.GetMenuItemCount(hMenu)
End Function

Public Function RemoveMenu(ByVal hMenu As LongPtr, ByVal uPosition As Long, ByVal uFlags As Long) As Long
    RemoveMenu = MenuBars.RemoveMenu(hMenu, uPosition, uFlags)
End Function

Public Function InsertMenuItemW(ByVal hMenu As LongPtr, ByVal item As Long, ByVal fByPosition As Long, ByVal lpmi As LongPtr) As Long
    InsertMenuItemW = MenuBars.InsertMenuItemW(hMenu, item, fByPosition, lpmi)
End Function

Public Function SetMenuItemInfoW(ByVal hMenu As LongPtr, ByVal item As Long, ByVal fByPosition As Long, ByVal lpmi As LongPtr) As Long
    SetMenuItemInfoW = MenuBars.SetMenuItemInfoW(hMenu, item, fByPosition, lpmi)
End Function

Public Function SetMenuDefaultItem(ByVal hMenu As LongPtr, ByVal uItem As Long, ByVal fByPos As Long) As Long
    SetMenuDefaultItem = MenuBars.SetMenuDefaultItem(hMenu, uItem, fByPos)
End Function

Public Function TrackPopupMenu(ByVal hMenu As LongPtr, ByVal uFlags As Long, ByVal X As Long, ByVal Y As Long, ByVal nReserved As Long, _
    ByVal hWnd As LongPtr, ByVal prcRect As LongPtr) As Long
    TrackPopupMenu = MenuBars.TrackPopupMenu(hMenu, uFlags, X, Y, nReserved, hWnd, prcRect)
End Function

Public Function GetSysColor(ByVal nIndex As Long) As Long
    GetSysColor = Gdi.GetSysColor(nIndex)
End Function

Public Function GetSysColorBrush(ByVal nIndex As Long) As LongPtr
    GetSysColorBrush = Gdi.GetSysColorBrush(nIndex)
End Function

' (only for the small icon of a class of windows, which has no use here)
Public Function LoadImageW(ByVal hInst As LongPtr, ByVal name As LongPtr, ByVal uType As Long, ByVal cx As Long, ByVal cy As Long, ByVal fuLoad As Long) As LongPtr
End Function

Public Function LoadIconW(ByVal hInstance As LongPtr, ByVal lpIconName As LongPtr) As LongPtr
    LoadIconW = Gdi.LoadIconW(hInstance, lpIconName)
End Function

Public Function GetComboBoxInfo(ByVal hwndCombo As LongPtr, ByVal pcbi As LongPtr) As Long
    GetComboBoxInfo = ComboBoxes.GetComboBoxInfo(hwndCombo, pcbi)
End Function

Public Function CreateSolidBrush(ByVal color As Long) As LongPtr
    CreateSolidBrush = Gdi.CreateSolidBrush(color)
End Function

Public Function DeleteObject(ByVal ho As LongPtr) As Long
    DeleteObject = Gdi.DeleteObject(ho)
End Function

Public Function SelectObject(ByVal hDC As LongPtr, ByVal h As LongPtr) As LongPtr
    SelectObject = Gdi.SelectObject(hDC, h)
End Function

Public Function SetTextColor(ByVal hDC As LongPtr, ByVal color As Long) As Long
    SetTextColor = Gdi.SetTextColor(hDC, color)
End Function

Public Function SetBkColor(ByVal hDC As LongPtr, ByVal color As Long) As Long
    SetBkColor = Gdi.SetBkColor(hDC, color)
End Function

Public Function SetBkMode(ByVal hDC As LongPtr, ByVal mode As Long) As Long
    SetBkMode = Gdi.SetBkMode(hDC, mode)
End Function

Public Function SetTextAlign(ByVal hDC As LongPtr, ByVal align As Long) As Long
    SetTextAlign = Gdi.SetTextAlign(hDC, align)
End Function

Public Function GetTextAlign(ByVal hDC As LongPtr) As Long
    GetTextAlign = Gdi.GetTextAlign(hDC)
End Function

Public Function GetStockObject(ByVal i As Long) As LongPtr
    GetStockObject = Gdi.GetStockObject(i)
End Function

Public Function CreatePen(ByVal iStyle As Long, ByVal cWidth As Long, ByVal color As Long) As LongPtr
    CreatePen = Gdi.CreatePen(iStyle, cWidth, color)
End Function

Public Function CreateBitmap(ByVal nWidth As Long, ByVal nHeight As Long, ByVal nPlanes As Long, ByVal nBitCount As Long, _
    ByVal lpBits As LongPtr) As LongPtr
    CreateBitmap = Gdi.CreateBitmap(nWidth, nHeight, nPlanes, nBitCount, lpBits)
End Function

Public Function CreatePatternBrush(ByVal hbm As LongPtr) As LongPtr
    CreatePatternBrush = Gdi.CreatePatternBrush(hbm)
End Function

Public Function CreateHatchBrush(ByVal iHatch As Long, ByVal color As Long) As LongPtr
    CreateHatchBrush = Gdi.CreateHatchBrush(iHatch, color)
End Function

Public Function SetROP2(ByVal hDC As LongPtr, ByVal rop2 As Long) As Long
    SetROP2 = Gdi.SetROP2(hDC, rop2)
End Function

Public Function MoveToEx(ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal lppt As LongPtr) As Long
    MoveToEx = Gdi.MoveToEx(hDC, x, y, lppt)
End Function

Public Function LineTo(ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long) As Long
    LineTo = Gdi.LineTo(hDC, x, y)
End Function

Public Function Rectangle(ByVal hDC As LongPtr, ByVal left As Long, ByVal top As Long, ByVal right As Long, ByVal bottom As Long) As Long
    Rectangle = Gdi.Rectangle(hDC, left, top, right, bottom)
End Function

Public Function RoundRect(ByVal hDC As LongPtr, ByVal left As Long, ByVal top As Long, ByVal right As Long, ByVal bottom As Long, _
    ByVal width As Long, ByVal height As Long) As Long
    RoundRect = Gdi.RoundRect(hDC, left, top, right, bottom, width, height)
End Function

Public Function Ellipse(ByVal hDC As LongPtr, ByVal left As Long, ByVal top As Long, ByVal right As Long, ByVal bottom As Long) As Long
    Ellipse = Gdi.Ellipse(hDC, left, top, right, bottom)
End Function

Public Function Arc(ByVal hDC As LongPtr, ByVal x1 As Long, ByVal y1 As Long, ByVal x2 As Long, ByVal y2 As Long, ByVal x3 As Long, ByVal y3 As Long, _
    ByVal x4 As Long, ByVal y4 As Long) As Long
    Arc = Gdi.Arc(hDC, x1, y1, x2, y2, x3, y3, x4, y4)
End Function

Public Function Pie(ByVal hDC As LongPtr, ByVal left As Long, ByVal top As Long, ByVal right As Long, ByVal bottom As Long, ByVal xr1 As Long, _
    ByVal yr1 As Long, ByVal xr2 As Long, ByVal yr2 As Long) As Long
    Pie = Gdi.Pie(hDC, left, top, right, bottom, xr1, yr1, xr2, yr2)
End Function

Public Function GetPixel(ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long) As Long
    GetPixel = Gdi.GetPixel(hDC, x, y)
End Function

Public Function CreateCompatibleDC(ByVal hDC As LongPtr) As LongPtr
    CreateCompatibleDC = Gdi.CreateCompatibleDC(hDC)
End Function

Public Function DeleteDC(ByVal hDC As LongPtr) As Long
    DeleteDC = Gdi.DeleteDC(hDC)
End Function

Public Function LPtoDP(ByVal hDC As LongPtr, ByVal lppt As LongPtr, ByVal c As Long) As Long
    LPtoDP = Gdi.LPtoDP(hDC, lppt, c)
End Function

Public Function SaveDC(ByVal hDC As LongPtr) As Long
    SaveDC = Gdi.SaveDC(hDC)
End Function

Public Function RestoreDC(ByVal hDC As LongPtr, ByVal nSavedDC As Long) As Long
    RestoreDC = Gdi.RestoreDC(hDC, nSavedDC)
End Function

Public Function CreateDIBSection(ByVal hDC As LongPtr, ByVal pbmi As LongPtr, ByVal usage As Long, ByVal ppvBits As LongPtr, _
    ByVal hSection As LongPtr, ByVal offset As Long) As LongPtr
    CreateDIBSection = Gdi.CreateDIBSection(hDC, pbmi, usage, ppvBits, hSection, offset)
End Function

Public Function BitBlt(ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal hdcSrc As LongPtr, _
    ByVal x1 As Long, ByVal y1 As Long, ByVal rop As Long) As Long
    BitBlt = Gdi.BitBlt(hDC, x, y, cx, cy, hdcSrc, x1, y1, rop)
End Function

Public Function StretchBlt(ByVal hdcDest As LongPtr, ByVal xDest As Long, ByVal yDest As Long, ByVal wDest As Long, ByVal hDest As Long, _
    ByVal hdcSrc As LongPtr, ByVal xSrc As Long, ByVal ySrc As Long, ByVal wSrc As Long, ByVal hSrc As Long, ByVal rop As Long) As Long
    StretchBlt = Gdi.StretchBlt(hdcDest, xDest, yDest, wDest, hDest, hdcSrc, xSrc, ySrc, wSrc, hSrc, rop)
End Function

Public Function SetStretchBltMode(ByVal hDC As LongPtr, ByVal mode As Long) As Long
    SetStretchBltMode = Gdi.SetStretchBltMode(hDC, mode)
End Function

Public Function GdiAlphaBlend(ByVal hdcDest As LongPtr, ByVal xoriginDest As Long, ByVal yoriginDest As Long, ByVal wDest As Long, _
    ByVal hDest As Long, ByVal hdcSrc As LongPtr, ByVal xoriginSrc As Long, ByVal yoriginSrc As Long, ByVal wSrc As Long, ByVal hSrc As Long, _
    ByVal ftn As Long) As Long
    GdiAlphaBlend = Gdi.GdiAlphaBlend(hdcDest, xoriginDest, yoriginDest, wDest, hDest, hdcSrc, xoriginSrc, yoriginSrc, wSrc, hSrc, ftn)
End Function

Public Function GdiFlush() As Long
    GdiFlush = Gdi.GdiFlush()
End Function

Public Function IntersectClipRect(ByVal hDC As LongPtr, ByVal left As Long, ByVal top As Long, ByVal right As Long, ByVal bottom As Long) As Long
    IntersectClipRect = Gdi.IntersectClipRect(hDC, left, top, right, bottom)
End Function

Public Function SetMapMode(ByVal hDC As LongPtr, ByVal iMode As Long) As Long
    SetMapMode = Gdi.SetMapMode(hDC, iMode)
End Function

Public Function SetViewportOrgEx(ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal lppt As LongPtr) As Long
    SetViewportOrgEx = Gdi.SetViewportOrgEx(hDC, x, y, lppt)
End Function

Public Function SetViewportExtEx(ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal lpsz As LongPtr) As Long
    SetViewportExtEx = Gdi.SetViewportExtEx(hDC, x, y, lpsz)
End Function

Public Function SetMetaFileBitsEx(ByVal cbBuffer As Long, ByVal lpData As LongPtr) As LongPtr
    SetMetaFileBitsEx = Gdi.SetMetaFileBitsEx(cbBuffer, lpData)
End Function

Public Function PlayMetaFile(ByVal hDC As LongPtr, ByVal hmf As LongPtr) As Long
    PlayMetaFile = Gdi.PlayMetaFile(hDC, hmf)
End Function

Public Function DeleteMetaFile(ByVal hmf As LongPtr) As Long
    DeleteMetaFile = Gdi.DeleteMetaFile(hmf)
End Function

Public Function SetEnhMetaFileBits(ByVal nSize As Long, ByVal pb As LongPtr) As LongPtr
    SetEnhMetaFileBits = Gdi.SetEnhMetaFileBits(nSize, pb)
End Function

Public Function PlayEnhMetaFile(ByVal hDC As LongPtr, ByVal hmf As LongPtr, ByVal lprect As LongPtr) As Long
    PlayEnhMetaFile = Gdi.PlayEnhMetaFile(hDC, hmf, lprect)
End Function

Public Function DeleteEnhMetaFile(ByVal hmf As LongPtr) As Long
    DeleteEnhMetaFile = Gdi.DeleteEnhMetaFile(hmf)
End Function

Public Function CreateIconFromResourceEx(ByVal presbits As LongPtr, ByVal dwResSize As Long, ByVal fIcon As Long, ByVal dwVer As Long, _
    ByVal cxDesired As Long, ByVal cyDesired As Long, ByVal Flags As Long) As LongPtr
    CreateIconFromResourceEx = Gdi.CreateIconFromResourceEx(presbits, dwResSize, fIcon, dwVer, cxDesired, cyDesired, Flags)
End Function

Public Function DrawIconEx(ByVal hDC As LongPtr, ByVal xLeft As Long, ByVal yTop As Long, ByVal hIcon As LongPtr, ByVal cxWidth As Long, _
    ByVal cyWidth As Long, ByVal istepIfAniCur As Long, ByVal hbrFlickerFreeDraw As LongPtr, ByVal diFlags As Long) As Long
    DrawIconEx = Gdi.DrawIconEx(hDC, xLeft, yTop, hIcon, cxWidth, cyWidth, istepIfAniCur, hbrFlickerFreeDraw, diFlags)
End Function

Public Function TextOutW(ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal lpString As LongPtr, ByVal c As Long) As Long
    TextOutW = GdiText.TextOutW(hDC, x, y, lpString, c)
End Function

Public Function GetTextExtentPoint32W(ByVal hDC As LongPtr, ByVal lpString As LongPtr, ByVal c As Long, ByVal psizl As LongPtr) As Long
    GetTextExtentPoint32W = GdiText.GetTextExtentPoint32W(hDC, lpString, c, psizl)
End Function

Public Function TabbedTextOutW(ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal lpString As LongPtr, ByVal chCount As Long, _
    ByVal nTabPositions As Long, ByVal lpnTabStopPositions As LongPtr, ByVal nTabOrigin As Long) As Long
    TabbedTextOutW = GdiText.TabbedTextOutW(hDC, x, y, lpString, chCount, nTabPositions, lpnTabStopPositions, nTabOrigin)
End Function

Public Function GetTabbedTextExtentW(ByVal hDC As LongPtr, ByVal lpString As LongPtr, ByVal chCount As Long, ByVal nTabPositions As Long, _
    ByVal lpnTabStopPositions As LongPtr) As Long
    GetTabbedTextExtentW = GdiText.GetTabbedTextExtentW(hDC, lpString, chCount, nTabPositions, lpnTabStopPositions)
End Function

Public Function CreateFontW(ByVal cHeight As Long, ByVal cWidth As Long, ByVal cEscapement As Long, ByVal cOrientation As Long, _
    ByVal cWeight As Long, ByVal bItalic As Long, ByVal bUnderline As Long, ByVal bStrikeOut As Long, ByVal iCharSet As Long, _
    ByVal iOutPrecision As Long, ByVal iClipPrecision As Long, ByVal iQuality As Long, ByVal iPitchAndFamily As Long, _
    ByVal pszFaceName As LongPtr) As LongPtr
    CreateFontW = GdiFonts.CreateFontW(cHeight, cWidth, cEscapement, cOrientation, cWeight, bItalic, bUnderline, bStrikeOut, iCharSet, iOutPrecision, iClipPrecision, iQuality, iPitchAndFamily, pszFaceName)
End Function

Public Function GetTextMetricsW(ByVal hDC As LongPtr, ByVal lptm As LongPtr) As Long
    GetTextMetricsW = GdiText.GetTextMetricsW(hDC, lptm)
End Function

Public Function GetTextFaceW(ByVal hDC As LongPtr, ByVal c As Long, ByVal lpName As LongPtr) As Long
    GetTextFaceW = GdiFonts.GetTextFaceW(hDC, c, lpName)
End Function

Public Function GetTextExtentExPointW(ByVal hDC As LongPtr, ByVal lpString As LongPtr, ByVal cchString As Long, ByVal nMaxExtent As Long, _
    ByVal lpnFit As LongPtr, ByVal lpnDx As LongPtr, ByVal lpSize As LongPtr) As Long
    GetTextExtentExPointW = GdiText.GetTextExtentExPointW(hDC, lpString, cchString, nMaxExtent, lpnFit, lpnDx, lpSize)
End Function

Public Function GetCharWidthInfo(ByVal hDC As LongPtr, ByVal lpInfo As LongPtr) As Long
    GetCharWidthInfo = GdiFonts.GetCharWidthInfo(hDC, lpInfo)
End Function

Public Function MonitorFromPoint(ByVal Point As LongLong, ByVal dwFlags As Long) As LongPtr
    MonitorFromPoint = XScreens.MonitorFromPoint(Point, dwFlags)
End Function

Public Function MonitorFromWindow(ByVal hWnd As LongPtr, ByVal dwFlags As Long) As LongPtr
    MonitorFromWindow = XScreens.MonitorFromWindow(hWnd, dwFlags)
End Function

Public Function GetMonitorInfoW(ByVal hMonitor As LongPtr, ByVal lpmi As LongPtr) As Long
    GetMonitorInfoW = XScreens.GetMonitorInfoW(hMonitor, lpmi)
End Function

' The program ends. 0: the windows of this thread hear it: boxes close. 1: no thread has a form any more.
Public Sub EndWindows(ByVal What As LongLong)
    XEvents.EndHome What
End Sub
