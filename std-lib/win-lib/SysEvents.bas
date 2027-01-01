Attribute VB_Name = "SysEvents"
' What Windows tells the SysInfo objects of a thread: a hidden top-level window gets the notices (a window that is only for messages gets none
' that go to all). lin-lib has a module with the same procedures.
Option Explicit

Private Declare Function RegisterDeviceNotificationW Lib "user32" (ByVal hRecipient As LongPtr, ByVal NotificationFilter As LongPtr, ByVal Flags As Long) As LongPtr
Private Declare Function RegisterPowerSettingNotification Lib "user32" (ByVal hRecipient As LongPtr, ByVal PowerSettingGuid As LongPtr, ByVal Flags As Long) As LongPtr
Private Declare Function RegisterSuspendResumeNotification Lib "user32" (ByVal hRecipient As LongPtr, ByVal Flags As Long) As LongPtr
Private Declare Function AddClipboardFormatListener Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function WTSRegisterSessionNotification Lib "wtsapi32" (ByVal hWnd As LongPtr, ByVal dwFlags As Long) As Long
Private Declare Function UnregisterDeviceNotification Lib "user32" (ByVal Handle As LongPtr) As Long
Private Declare Function UnregisterPowerSettingNotification Lib "user32" (ByVal Handle As LongPtr) As Long
Private Declare Function UnregisterSuspendResumeNotification Lib "user32" (ByVal Handle As LongPtr) As Long
Private Declare Function RemoveClipboardFormatListener Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function WTSUnRegisterSessionNotification Lib "wtsapi32" (ByVal hWnd As LongPtr) As Long
Private Declare Function UnhookWindowsHookEx Lib "user32" (ByVal hhk As LongPtr) As Long
Private Declare Function UnhookWinEvent Lib "user32" (ByVal hWinEventHook As LongPtr) As Long
Private Declare Function RegisterHotKey Lib "user32" (ByVal hWnd As LongPtr, ByVal id As Long, ByVal fsModifiers As Long, ByVal vk As Long) As Long
Private Declare Function UnregisterHotKey Lib "user32" (ByVal hWnd As LongPtr, ByVal id As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
Private Declare Function CancelMibChangeNotify2 Lib "iphlpapi" (ByVal NotificationHandle As LongPtr) As Long
Private Declare Function SetWindowsHookExW Lib "user32" (ByVal idHook As Long, ByVal lpfn As LongPtr, ByVal hmod As LongPtr, ByVal dwThreadId As Long) As LongPtr
Private Declare Function CallNextHookEx Lib "user32" (ByVal hhk As LongPtr, ByVal nCode As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare Function SetWinEventHook Lib "user32" (ByVal eventMin As Long, ByVal eventMax As Long, ByVal hmodWinEventProc As LongPtr, _
    ByVal pfnWinEventProc As LongPtr, ByVal idProcess As Long, ByVal idThread As Long, ByVal dwFlags As Long) As LongPtr
Private Declare Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As LongPtr, ByVal lpdwProcessId As LongPtr) As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare Function CreateMemoryResourceNotification Lib "kernel32" (ByVal NotificationType As Long) As LongPtr
Private Declare Function QueryMemoryResourceNotification Lib "kernel32" (ByVal ResourceNotificationHandle As LongPtr, ByVal ResourceState As LongPtr) As Long
Private Declare Function RegisterWaitForSingleObject Lib "kernel32" (ByVal phNewWaitObject As LongPtr, ByVal hObject As LongPtr, ByVal Callback As LongPtr, _
    ByVal Context As LongPtr, ByVal dwMilliseconds As Long, ByVal dwFlags As Long) As Long
Private Declare Function UnregisterWaitEx Lib "kernel32" (ByVal WaitHandle As LongPtr, ByVal CompletionEvent As LongPtr) As Long
Private Declare Function NotifyRouteChange2 Lib "iphlpapi" (ByVal AddressFamily As Integer, ByVal Callback As LongPtr, ByVal CallerContext As LongPtr, _
    ByVal InitialNotification As Byte, ByVal NotificationHandle As LongPtr) As Long
Private Declare Function NotifyIpInterfaceChange Lib "iphlpapi" (ByVal Family As Integer, ByVal Callback As LongPtr, ByVal CallerContext As LongPtr, _
    ByVal InitialNotification As Byte, ByVal NotificationHandle As LongPtr) As Long
Private Declare Function GetIpInterfaceEntry Lib "iphlpapi" (ByVal Row As LongPtr) As Long
Private Declare Function GetIpForwardTable2 Lib "iphlpapi" (ByVal Family As Integer, ByVal Table As LongPtr) As Long
Private Declare Sub FreeMibTable Lib "iphlpapi" (ByVal Memory As LongPtr)
Private Declare Function GetSystemPowerStatus Lib "kernel32" (ByVal lpSystemPowerStatus As LongPtr) As Long
Private Declare Function RtlGetVersion Lib "ntdll" (ByVal lpVersionInformation As LongPtr) As Long

Private Const WATCH_CLASS As String = "UBE.SysInfo"
Private Const WM_WAKE As Long = 32768              ' WM_APP: the last object of the thread is gone
Private Const WM_LAYOUT As Long = 32769            ' the keyboard has another layout
Private Const WM_MEMORY As Long = 32770            ' the memory is short
Private Const WM_ROUTES As Long = 32771            ' a route came or went
Private Const TIMER_THEME As Long = 1
Private Const TIMER_ROUTES As Long = 2
Private Const TIMER_MEMORY As Long = 3
Private mKnown As Long                             ' 1: the window's class is
Private PerThread mWatch As SysWatch                ' what is to be undone, the window's destruction last
Private PerThread mWindow As LongLong
' What was told last
Private PerThread mIsAsleep As Boolean
Private PerThread mScreen As Long                  ' 0 not known, 1 on, 2 off
Private PerThread mIsActive As Boolean
Private PerThread mRoutes As LongLong
Private PerThread mMemory As LongLong
Private PerThread mMemoryWait As LongLong          ' 0 while the memory is short

' Begins to watch for this thread. Gives what WatchWake needs, 0 when Windows has no window left.
Public Function WatchStart() As LongLong
    Dim wc(0 To 9) As LongLong, h As LongLong, r As LongLong, d(0 To 7) As Long       ' WNDCLASSEXW
    If AtomicExchange(mKnown, 1) = 0 Then
        MemLong(VarPtr(wc(0))) = 80
        wc(1) = AddressOf WatchProc
        wc(3) = SysInstance()
        wc(8) = StrPtr(WATCH_CLASS)
        Win32.RegisterClassExW VarPtr(wc(0))
    End If
    h = Win32.CreateWindowExW(0, StrPtr(WATCH_CLASS), 0, &H80000000, 0, 0, 0, 0, 0, 0, SysInstance(), 0)
    If h = 0 Then Exit Function
    Set mWatch = New SysWatch
    mWatch.Wake = h
    mWatch.AtEnd AddressOf DropWindow, h
    mWindow = h
    mIsAsleep = False: mScreen = 0
    WatchStart = h
    If [@Handled]("SysInfo", "PowerSuspend") Then
        AskSleeps
    ElseIf [@Handled]("SysInfo", "PowerResume") Then
        AskSleeps
    End If
    If [@Handled]("SysInfo", "MonitorPower") Then
        d(0) = &H6FE69556: d(1) = &H47A0704A: d(2) = &H8DC2248F: d(3) = &H47DA6F93       ' GUID_CONSOLE_DISPLAY_STATE
        mWatch.AtEnd AddressOf DropMonitor, RegisterPowerSettingNotification(h, VarPtr(d(0)), 0)
    End If
    If [@Handled]("SysInfo", "DeviceArrival") Then
        AskDevices
    ElseIf [@Handled]("SysInfo", "DeviceRemoveComplete") Then
        AskDevices
    ElseIf [@Handled]("SysInfo", "DeviceOtherEvent") Then
        AskDevices
    End If
    If [@Handled]("SysInfo", "ClipboardChanged") Then
        AddClipboardFormatListener h
        mWatch.AtEnd AddressOf DropClipboard, h
    End If
    If [@Handled]("SysInfo", "SessionLocked") Then
        AskSession
    ElseIf [@Handled]("SysInfo", "SessionUnlocked") Then
        AskSession
    ElseIf [@Handled]("SysInfo", "SessionConnected") Then
        AskSession
    ElseIf [@Handled]("SysInfo", "SessionDisconnected") Then
        AskSession
    End If
    If [@Handled]("SysInfo", "KeyboardLayoutChanged") Then
        mWatch.AtEnd AddressOf DropLayouts, SetWindowsHookExW(4, AddressOf LayoutHook, 0, Win32.GetCurrentThreadId())      ' WH_CALLWNDPROC
    End If
    If [@Handled]("SysInfo", "ProgramActivated") Then
        AskFront
    ElseIf [@Handled]("SysInfo", "ProgramDeactivated") Then
        AskFront
    End If
    If [@Handled]("SysInfo", "LowMemory") Then
        mMemory = CreateMemoryResourceNotification(0)
        If mMemory <> 0 Then
            mWatch.AtEnd AddressOf DropMemory, mMemory
            AskMemory
        End If
    End If
    If [@Handled]("SysInfo", "NetworkChanged") Then
        mRoutes = RoutesNow()
        NotifyRouteChange2 0, AddressOf RouteCame, h, 0, VarPtr(r)
        mWatch.AtEnd AddressOf DropRoutes, r
        r = 0
        NotifyIpInterfaceChange 0, AddressOf RouteCame, h, 0, VarPtr(r)
        mWatch.AtEnd AddressOf DropRoutes, r
    End If
End Function

Public Sub WatchStop()
    Set mWatch = Nothing
End Sub

' From any thread: the thread with that window looks whether it still has objects.
Public Sub WatchWake(ByVal Window As LongLong)
    Win32.PostMessageW Window, WM_WAKE, 0, 0
End Sub

' Windows gives the key (its code + 256 * Shift) to this thread. False: another program has it.
Public Function HotKeyAdd(ByVal Key As Long) As Boolean
    Dim s As Long
    If mWindow = 0 Then Exit Function
    s = Key \ 256
    UnregisterHotKey mWindow, Key
    ' MOD_ALT 1, MOD_CONTROL 2, MOD_SHIFT 4, MOD_WIN 8, MOD_NOREPEAT
    HotKeyAdd = (RegisterHotKey(mWindow, Key, (s And 10) Or (s And 1) * 4 Or (s And 4) \ 4 Or &H4000, Key And 255) <> 0)
End Function

Public Sub HotKeyDrop(ByVal Key As Long)
    UnregisterHotKey mWindow, Key
End Sub

' ---------------------------------------------------------------- asking for notices

' (a computer that never sleeps deeply tells only those who ask)
Private Sub AskSleeps()
    mWatch.AtEnd AddressOf DropSleeps, RegisterSuspendResumeNotification(mWindow, 0)
End Sub

' Devices of every kind; drives and ports are told without asking.
Private Sub AskDevices()
    Dim d(0 To 7) As Long
    d(0) = 32: d(1) = 5                            ' DEV_BROADCAST_DEVICEINTERFACE
    mWatch.AtEnd AddressOf DropDevices, RegisterDeviceNotificationW(mWindow, VarPtr(d(0)), 4)        ' DEVICE_NOTIFY_ALL_INTERFACE_CLASSES
End Sub

Private Sub AskSession()
    WTSRegisterSessionNotification mWindow, 0
    mWatch.AtEnd AddressOf DropSession, mWindow
End Sub

Private Sub AskFront()
    mIsActive = IsFront()
    mWatch.AtEnd AddressOf DropFront, SetWinEventHook(3, 3, 0, AddressOf FrontCame, 0, 0, 0)         ' EVENT_SYSTEM_FOREGROUND
End Sub

' Once: a pool of Windows' threads waits for it.
Private Sub AskMemory()
    Dim h As LongLong
    If RegisterWaitForSingleObject(VarPtr(h), mMemory, AddressOf MemoryCame, mWindow, -1, 8) <> 0 Then mMemoryWait = h
End Sub

' ---------------------------------------------------------------- and ending them (SysWatch)

Private Function DropWindow(ByVal Block As LongLong, ByVal Handle As LongLong, ByVal B As LongLong) As Long
    mWindow = 0
    Win32.DestroyWindow Handle
End Function

Private Function DropMonitor(ByVal Block As LongLong, ByVal Handle As LongLong, ByVal B As LongLong) As Long
    UnregisterPowerSettingNotification Handle
End Function

Private Function DropClipboard(ByVal Block As LongLong, ByVal Handle As LongLong, ByVal B As LongLong) As Long
    RemoveClipboardFormatListener Handle
End Function

Private Function DropLayouts(ByVal Block As LongLong, ByVal Handle As LongLong, ByVal B As LongLong) As Long
    UnhookWindowsHookEx Handle
End Function

Private Function DropMemory(ByVal Block As LongLong, ByVal Handle As LongLong, ByVal B As LongLong) As Long
    EndWait
    CloseHandle Handle
End Function

' (it waits for a MemoryCame that runs)
Private Sub EndWait()
    If mMemoryWait <> 0 Then UnregisterWaitEx mMemoryWait, -1
    mMemoryWait = 0
End Sub

' (so does this for a RouteCame)
Private Function DropRoutes(ByVal Block As LongLong, ByVal Handle As LongLong, ByVal B As LongLong) As Long
    If Handle <> 0 Then CancelMibChangeNotify2 Handle
End Function

Private Function DropSleeps(ByVal Block As LongLong, ByVal Handle As LongLong, ByVal B As LongLong) As Long
    UnregisterSuspendResumeNotification Handle
End Function

Private Function DropDevices(ByVal Block As LongLong, ByVal Handle As LongLong, ByVal B As LongLong) As Long
    UnregisterDeviceNotification Handle
End Function

Private Function DropSession(ByVal Block As LongLong, ByVal Handle As LongLong, ByVal B As LongLong) As Long
    WTSUnRegisterSessionNotification Handle
End Function

Private Function DropFront(ByVal Block As LongLong, ByVal Handle As LongLong, ByVal B As LongLong) As Long
    UnhookWinEvent Handle
End Function

' ---------------------------------------------------------------- what comes

Private Function WatchProc(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Dim cancel As Boolean, s As String
    If mWindow = 0 Then WatchProc = Win32.DefWindowProcW(hWnd, Msg, W, L): Exit Function
    If Msg = 16 Then Exit Function                 ' WM_CLOSE, sent to every window of a program that is to end: this one stays until then
    Select Case Msg
    Case WM_WAKE
        StopIfIdle
    Case 17                                        ' WM_QUERYENDSESSION
        If [@Handled]("SysInfo", "SessionEnding") Then Announce TellSessionEnding, IIf((L And &H80000000^) <> 0, 1, IIf((L And 1) <> 0, 2, 0)), Cancel:=cancel
        If Not cancel Then WatchProc = 1
    Case 22                                        ' WM_ENDSESSION: a program without forms ends here, as with End
        If [@Handled]("SysInfo", "SessionEnding") Then
            If ProjectCarried Then
                If W <> 0 Then If NoneLoaded() Then Runtime.EventEnd 0
            Else
                If W <> 0 Then If NoForms() Then Runtime.EventEnd 0
            End If
        End If
    Case 21                                        ' WM_SYSCOLORCHANGE
        Announce TellSysColors
        If [@Handled]("SysInfo", "ThemeChanged") Then Win32.SetTimer hWnd, TIMER_THEME, 100, 0
    Case 26                                        ' WM_SETTINGCHANGE
        Announce TellSetting, SignedWord(W)
        s = WideText(L)
        If [@Handled]("SysInfo", "LocaleChanged") Then If s = "intl" Then Announce TellLocale
        If [@Handled]("SysInfo", "ThemeChanged") Then
            If s = "ImmersiveColorSet" Or W = 42 Then Win32.SetTimer hWnd, TIMER_THEME, 100, 0
        End If
    Case 794, 800                                  ' WM_THEMECHANGED, WM_DWMCOLORIZATIONCOLORCHANGED
        If [@Handled]("SysInfo", "ThemeChanged") Then Win32.SetTimer hWnd, TIMER_THEME, 100, 0
    Case 27: Announce TellDevMode                  ' WM_DEVMODECHANGE
    Case 29: Announce TellFonts                    ' WM_FONTCHANGE
    Case 30: Announce TellTime                     ' WM_TIMECHANGE
    Case 126: Announce TellDisplay                 ' WM_DISPLAYCHANGE
    Case 797: Announce TellClipboard               ' WM_CLIPBOARDUPDATE
    Case 536: WatchProc = PowerNotice(W, L)        ' WM_POWERBROADCAST
    Case 537: WatchProc = DeviceNotice(W, L)       ' WM_DEVICECHANGE
    Case 689: SessionNotice W                      ' WM_WTSSESSION_CHANGE
    Case 798: Announce TellCompositor              ' WM_DWMCOMPOSITIONCHANGED (since Windows 8 it is always on)
    Case 786: Announce TellHotKey, W And 255, W \ 256       ' WM_HOTKEY
    Case WM_LAYOUT: Announce TellKeyboardLayout
    Case WM_MEMORY
        If [@Handled]("SysInfo", "LowMemory") Then
            EndWait
            Win32.SetTimer hWnd, TIMER_MEMORY, 30000, 0
            Announce TellLowMemory
        End If
    Case WM_ROUTES
        Win32.SetTimer hWnd, TIMER_ROUTES, 300, 0
    Case 275: TimeOver W                           ' WM_TIMER
    Case Else
        WatchProc = Win32.DefWindowProcW(hWnd, Msg, W, L)
    End Select
End Function

' The text at an address, up to its zero.
Private Function WideText(ByVal P As LongLong) As String
    Dim n As LongLong
    If P = 0 Then Exit Function
    Do While MemInteger(P + n * 2) <> 0
        n = n + 1
    Loop
    WideText = String$(n, 0)
    MemCopy StrPtr(WideText), P, n * 2
End Function

Private Function SignedWord(ByVal W As LongLong) As Long
    SignedWord = MemInteger(VarPtr(W))
End Function

' Several notices of one kind have come to rest.
Private Sub TimeOver(ByVal Which As Long)
    Dim n As LongLong, low As Long
    Select Case Which
    Case TIMER_THEME
        If [@Handled]("SysInfo", "ThemeChanged") Then
            Win32.KillTimer mWindow, Which
            Announce TellTheme
        End If
    Case TIMER_ROUTES
        If [@Handled]("SysInfo", "NetworkChanged") Then
            Win32.KillTimer mWindow, Which
            n = RoutesNow()
            If n = mRoutes Then Exit Sub
            mRoutes = n
            Announce TellNetwork, -CLng(n <> 0)
        End If
    Case TIMER_MEMORY
        If [@Handled]("SysInfo", "LowMemory") Then
            QueryMemoryResourceNotification mMemory, VarPtr(low)
            If low <> 0 Then Exit Sub
            Win32.KillTimer mWindow, Which
            AskMemory
        End If
    End Select
End Sub

Private Function PowerNotice(ByVal What As LongLong, ByVal L As LongLong) As LongLong
    Dim cancel As Boolean, k As Long
    PowerNotice = 1
    Select Case What
    Case 0                                         ' PBT_APMQUERYSUSPEND
        Announce TellPowerQuerySuspend, Cancel:=cancel
        If cancel Then PowerNotice = &H424D5144    ' BROADCAST_QUERY_DENY
    Case 4                                         ' PBT_APMSUSPEND, which may come twice (AskSleeps)
        If Not mIsAsleep Then mIsAsleep = True: Announce TellPowerSuspend
    Case 18                                        ' PBT_APMRESUMEAUTOMATIC
        If mIsAsleep Then mIsAsleep = False: Announce TellPowerResume
    Case 10: Announce TellPowerStatus              ' PBT_APMPOWERSTATUSCHANGE
    Case 32787                                     ' PBT_POWERSETTINGCHANGE: 0 off, 1 on, 2 dimmed; the first one tells how it is now
        If [@Handled]("SysInfo", "MonitorPower") Then
            k = IIf(MemLong(L + 20) = 0, 2, 1)
            If k = mScreen Then Exit Function
            cancel = (mScreen = 0)
            mScreen = k
            If Not cancel Then Announce TellMonitorPower, -CLng(k = 1)
        End If
    End Select
End Function

' As VB6's control reads it: L is a DEV_BROADCAST_HDR (the kind of device at 4, its own part from 12 on).
Private Function DeviceNotice(ByVal What As LongLong, ByVal L As LongLong) As LongLong
    Dim cancel As Boolean, kind As Long, id As Long, data As Long, name As String, tell As SystemNotice, p As LongLong
    DeviceNotice = 1
    Select Case What
    Case 23                                        ' DBT_QUERYCHANGECONFIG
        Announce TellQueryConfig, Cancel:=cancel
        If cancel Then DeviceNotice = &H424D5144
        Exit Function
    Case 24                                        ' DBT_CONFIGCHANGED
        Announce TellConfigChanged, MemInteger(VarPtr(L) + 2) And 65535, MemInteger(VarPtr(L)) And 65535
        Exit Function
    Case 25
        Announce TellConfigCancelled
        Exit Function
    Case 65535                                     ' DBT_USERDEFINED: a text of one byte per letter, and what follows it
        If L = 0 Then Exit Function
        p = L + 12
        Do While MemByte(p) <> 0
            name = name & Chr$(MemByte(p))
            p = p + 1
        Loop
        Announce TellDeviceOther, MemLong(L + 4), Data:=p + 1, Name:=name
        Exit Function
    Case 32768: tell = TellDeviceArrival
    Case 32769: tell = TellDeviceQueryRemove
    Case 32770: tell = TellDeviceQueryRemoveFailed
    Case 32771: tell = TellDeviceRemovePending
    Case 32772: tell = TellDeviceRemoveComplete
    Case Else: Exit Function
    End Select
    If L = 0 Then Exit Function
    kind = MemLong(L + 4)
    Select Case kind
    Case 0, 4: id = MemLong(L + 12): data = MemLong(L + 16)               ' of the maker, network
    Case 1: id = MemLong(L + 12)
    Case 2: id = MemLong(L + 12): data = MemInteger(L + 16) And 65535     ' drives: a bit for each letter; 1 a disk in it, 2 on the network
    Case 3: name = WideText(L + 12)                              ' a port
    Case 5: name = WideText(L + 28)                              ' any other (only for those who ask: AskDevices)
    End Select
    Announce tell, kind, id, data, name, cancel
    If cancel Then DeviceNotice = IIf(What = 32769, &H424D5144, 1)
End Function

Private Sub SessionNotice(ByVal What As Long)
    Select Case What
    Case 1, 3: Announce TellSessionConnected, -CLng(What = 3)
    Case 2, 4: Announce TellSessionDisconnected, -CLng(What = 4)
    Case 7: Announce TellSessionLocked
    Case 8: Announce TellSessionUnlocked
    End Select
End Sub

' ---------------------------------------------------------------- what other parts of Windows call

' Before a message goes to a window of this thread: only those with the focus hear of a new layout (WM_INPUTLANGCHANGE).
Private Function LayoutHook(ByVal Code As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Dim msg(0 To 5) As LongLong
    If Code >= 0 And mWindow <> 0 Then
        If MemLong(L + 16) = 81 Then
            ' (it is sent on to the windows inside: one event for all)
            If Win32.PeekMessageW(VarPtr(msg(0)), mWindow, WM_LAYOUT, WM_LAYOUT, 0) = 0 Then Win32.PostMessageW mWindow, WM_LAYOUT, 0, 0
        End If
    End If
    LayoutHook = CallNextHookEx(0, Code, W, L)
End Function

' Another window is in front, of whatever program (called while this thread takes its messages).
Private Sub FrontCame(ByVal Hook As LongPtr, ByVal EventNumber As Long, ByVal hWnd As LongPtr, ByVal ObjectId As Long, ByVal ChildId As Long, _
    ByVal ThreadId As Long, ByVal When As Long)
    If mWindow = 0 Then Exit Sub
    If IsFront() = mIsActive Then Exit Sub
    mIsActive = Not mIsActive
    Announce IIf(mIsActive, TellActivated, TellDeactivated)
End Sub

' The window is not one of this thread's.
Public Function SysWindowElsewhere(ByVal hWnd As LongLong) As Boolean
    SysWindowElsewhere = GetWindowThreadProcessId(hWnd, 0) <> SysThreadId()
End Function

Private Function IsFront() As Boolean
    Dim id As Long
    GetWindowThreadProcessId GetForegroundWindow(), VarPtr(id)
    IsFront = (id = GetCurrentProcessId())
End Function

' (these two on threads of Windows' own)
Private Sub MemoryCame(ByVal Window As LongPtr, ByVal TimedOut As Byte)
    Win32.PostMessageW Window, WM_MEMORY, 0, 0
End Sub

Private Sub RouteCame(ByVal Window As LongPtr, ByVal Row As LongPtr, ByVal Kind As Long)
    Win32.PostMessageW Window, WM_ROUTES, 0, 0
End Sub

' The connections with a way out to other networks as one number, 0 for none.
Private Function RoutesNow() As LongLong
    Dim t As LongLong, i As Long, p As LongLong, k As LongLong
    If GetIpForwardTable2(0, VarPtr(t)) <> 0 Then Exit Function
    For i = 0 To MemLong(t) - 1
        p = t + 8 + i * 104^                       ' MIB_IPFORWARD_ROW2: interface 8, destination 12 (its length 40), family 44
        If MemByte(p + 40) = 0 Then
            k = MemLong(p + 8) * 64^ + MemInteger(p + 44)
            If IsJoined(p) Then RoutesNow = RoutesNow + k * k
        End If
    Next
    FreeMibTable t
End Function

' The interface of the route at P is connected (a fixed address keeps its route when the cable is out).
Private Function IsJoined(ByVal P As LongLong) As Boolean
    Dim r(0 To 20) As LongLong                     ' MIB_IPINTERFACE_ROW: Family 0, InterfaceLuid 8, Connected 156
    r(0) = MemInteger(P + 44) And &HFFFF&
    r(1) = MemLongLong(P)
    If GetIpInterfaceEntry(VarPtr(r(0))) <> 0 Then IsJoined = True: Exit Function
    IsJoined = MemByte(VarPtr(r(0)) + 156) <> 0
End Function

' ---------------------------------------------------------------- what the properties tell

' ACStatus, BatteryStatus, BatteryLifePercent (255: not known), BatteryLifeTime, BatteryFullTime (-1: not known).
Public Sub PowerValues(V() As Long)
    Dim s(0 To 2) As Long                          ' SYSTEM_POWER_STATUS
    V(0) = 255: V(1) = 255: V(2) = 255: V(3) = -1: V(4) = -1
    If GetSystemPowerStatus(VarPtr(s(0))) = 0 Then Exit Sub
    V(0) = MemByte(VarPtr(s(0))): V(1) = MemByte(VarPtr(s(0)) + 1): V(2) = MemByte(VarPtr(s(0)) + 2)
    V(3) = s(1): V(4) = s(2)
End Sub

' The kind of system, its major and minor version, its build.
Public Sub SystemNumbers(V() As Long)
    Dim o(0 To 68) As Long                         ' OSVERSIONINFOW
    o(0) = 276
    RtlGetVersion VarPtr(o(0))
    V(0) = 2: V(1) = o(1): V(2) = o(2): V(3) = o(3)
End Sub
