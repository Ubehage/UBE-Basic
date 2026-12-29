Attribute VB_Name = "XScreens"
' The monitors. As on Windows the corner of the main one is 0, 0 and what stands left of it or above has negative places; X counts from the
' corner of the whole picture, so OriginX and OriginY lie between. They stay as they were at the program's start.
Option Explicit

Private Declare Function XRRGetMonitors Lib "libXrandr.so.2" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, ByVal OnlyActive As Long, ByRef Count As Long) As LongPtr
Private Declare Sub XRRFreeMonitors Lib "libXrandr.so.2" (ByVal Monitors As LongPtr)
Private Declare Function XRRQueryExtension Lib "libXrandr.so.2" (ByVal Dpy As LongPtr, ByRef Events As Long, ByRef Errors As Long) As Long
Private Declare Sub XRRSelectInput Lib "libXrandr.so.2" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, ByVal Mask As Long)

Private Const MONITOR_SIZE As Long = 56        ' XRRMonitorInfo: primary at 8, x, y, width, height at 20
Private Type Monitor
    L As Long
    T As Long
    R As Long
    B As Long
End Type
Private PerThread mMonitors() As Monitor                 ' the main one is the first
Private PerThread mCount As Long
Public PerThread OriginX As Long
Public PerThread OriginY As Long
Public PerThread ScreenEvent As Long                     ' the event of X that tells that monitors changed, 0 for none
Private PerThread mWide As Long                          ' the whole picture
Private PerThread mHigh As Long

' False: nothing changed.
Public Function ReadScreens(ByVal AtStart As Boolean) As Boolean
    Dim p As LongLong, n As Long, i As Long, main As Long, whole As Monitor, r As LongLong, x As Long, y As Long, b As Long, d As Long
    Dim old() As Monitor, count As Long
    old = mMonitors: count = mCount
    If XLib.XGetGeometry(Dpy, RootWnd, r, x, y, whole.R, whole.B, b, d) = 0 Then
        whole.R = XLib.XDisplayWidth(Dpy, ScreenNumber): whole.B = XLib.XDisplayHeight(Dpy, ScreenNumber)
    End If
    ReadScreens = whole.R <> mWide Or whole.B <> mHigh
    mWide = whole.R: mHigh = whole.B
    On Error Resume Next                       ' (a system may be without this library)
    p = XRRGetMonitors(Dpy, RootWnd, 1, n)
    If AtStart And p <> 0 Then If XRRQueryExtension(Dpy, i, b) <> 0 Then ScreenEvent = i: XRRSelectInput Dpy, RootWnd, 1
    On Error GoTo 0
    If p = 0 Then n = 0
    mCount = 0
    ReDim mMonitors(0 To n)
    For i = 0 To n - 1
        If MemLong(p + i * MONITOR_SIZE + 8) <> 0 Then main = i
    Next
    AddMonitor p + main * MONITOR_SIZE, n
    For i = 0 To n - 1
        If i <> main Then AddMonitor p + i * MONITOR_SIZE, n
    Next
    If p <> 0 Then XRRFreeMonitors p
    If mCount = 0 Then mMonitors(0) = whole: mCount = 1
    If AtStart Then OriginX = mMonitors(0).L: OriginY = mMonitors(0).T
    For i = 0 To mCount - 1
        With mMonitors(i)
            .L = .L - OriginX: .R = .R - OriginX: .T = .T - OriginY: .B = .B - OriginY
        End With
    Next
    If mCount <> count Then
        ReadScreens = True
    Else
        For i = 0 To mCount - 1
            With mMonitors(i)
                If .L <> old(i).L Or .T <> old(i).T Or .R <> old(i).R Or .B <> old(i).B Then ReadScreens = True
            End With
        Next
    End If
    Gdi.GdiScreen ScreenDots, ScreenWide(), ScreenHigh()
End Function

' (one that shows the same as another counts once)
Private Sub AddMonitor(ByVal P As LongLong, ByVal Count As Long)
    Dim m As Monitor, i As Long
    If Count = 0 Then Exit Sub
    m.L = MemLong(P + 20): m.T = MemLong(P + 24): m.R = m.L + MemLong(P + 28): m.B = m.T + MemLong(P + 32)
    If m.R <= m.L Or m.B <= m.T Then Exit Sub
    For i = 0 To mCount - 1
        If m.L >= mMonitors(i).L And m.T >= mMonitors(i).T And m.R <= mMonitors(i).R And m.B <= mMonitors(i).B Then Exit Sub
    Next
    mMonitors(mCount) = m
    mCount = mCount + 1
End Sub

Public Function ScreenCount() As Long
    ScreenCount = mCount
End Function

Public Function ScreenWide() As Long
    ScreenWide = mMonitors(0).R - mMonitors(0).L
End Function

Public Function ScreenHigh() As Long
    ScreenHigh = mMonitors(0).B - mMonitors(0).T
End Function

' All monitors together: left, top, right, bottom.
Public Sub AllScreens(R() As Long)
    R(0) = -OriginX: R(1) = -OriginY
    R(2) = R(0) + mWide: R(3) = R(1) + mHigh
End Sub

' The part of the main monitor that no panel takes.
Public Sub WorkArea(R() As Long)
    AreaOf 0, R
End Sub

Private Sub AreaOf(ByVal Which As Long, R() As Long)
    Dim v() As LongLong, n As Long, i As Long, l As LongLong, t As LongLong
    With mMonitors(Which)
        R(0) = .L: R(1) = .T: R(2) = .R: R(3) = .B
        ' some window managers tell it for each monitor
        n = ReadLongs(RootWnd, AtomOf("_GTK_WORKAREAS_D0"), v)
        For i = 0 To n - 4 Step 4
            l = v(i) - OriginX: t = v(i + 1) - OriginY
            If v(i + 2) > 0 And v(i + 3) > 0 And l >= .L And t >= .T And l + v(i + 2) <= .R And t + v(i + 3) <= .B Then
                R(0) = l: R(1) = t: R(2) = l + v(i + 2): R(3) = t + v(i + 3)
                Exit Sub
            End If
        Next
    End With
    If ReadLongs(RootWnd, AtomOf("_NET_WORKAREA"), v) >= 4 Then
        l = v(0) - OriginX: t = v(1) - OriginY
        If l > R(0) And l < R(2) Then R(0) = l
        If t > R(1) And t < R(3) Then R(1) = t
        If l + v(2) < R(2) And l + v(2) > R(0) Then R(2) = l + v(2)
        If t + v(3) < R(3) And t + v(3) > R(1) Then R(3) = t + v(3)
    End If
End Sub

Private Function AtomOf(ByVal Name As String) As LongLong
    Dim b As LongLong, n As LongLong
    b = Utf8Of(Name, n)
    AtomOf = XLib.XInternAtom(Dpy, b, 0)
    MemFree b
End Function

' ---------------------------------------------------------------- as Windows' functions: the handle of a monitor is its number, from 1

' Flags: what for a place on none of them; 0 nothing, 1 the main one, 2 the nearest.
Public Function MonitorFromPoint(ByVal Point As LongLong, ByVal dwFlags As Long) As LongPtr
    Dim r(0 To 3) As Long
    XStart
    r(0) = MemLong(VarPtr(Point)): r(1) = MemLong(VarPtr(Point) + 4)
    r(2) = r(0) + 1: r(3) = r(1) + 1
    MonitorFromPoint = MonitorOf(r, dwFlags)
End Function

Public Function MonitorFromWindow(ByVal hWnd As LongPtr, ByVal dwFlags As Long) As LongPtr
    Dim r(0 To 3) As Long
    XStart
    Win32.GetWindowRect hWnd, VarPtr(r(0))
    MonitorFromWindow = MonitorOf(r, dwFlags)
End Function

' The one that has most of the rectangle.
Private Function MonitorOf(R() As Long, ByVal Flags As Long) As Long
    Dim i As Long, w As LongLong, h As LongLong, most As LongLong, far As LongLong, near As LongLong
    near = -1
    For i = 0 To mCount - 1
        With mMonitors(i)
            w = Less(R(2), .R) - More(R(0), .L): h = Less(R(3), .B) - More(R(1), .T)
        End With
        If w > 0 And h > 0 Then
            If w * h > most Then most = w * h: MonitorOf = i + 1
        ElseIf most = 0 And Flags = 2 Then
            If w > 0 Then w = 0
            If h > 0 Then h = 0
            far = w * w + h * h
            If near < 0 Or far < near Then near = far: MonitorOf = i + 1
        End If
    Next
    If MonitorOf = 0 And Flags = 1 Then MonitorOf = 1
End Function

Private Function Less(ByVal A As Long, ByVal B As Long) As Long
    Less = IIf(A < B, A, B)
End Function

Private Function More(ByVal A As Long, ByVal B As Long) As Long
    More = IIf(A > B, A, B)
End Function

Public Function GetMonitorInfoW(ByVal hMonitor As LongPtr, ByVal lpmi As LongPtr) As Long
    Dim a(0 To 3) As Long
    XStart
    If hMonitor < 1 Or hMonitor > mCount Then Exit Function
    With mMonitors(hMonitor - 1)
        MemLong(lpmi + 4) = .L: MemLong(lpmi + 8) = .T: MemLong(lpmi + 12) = .R: MemLong(lpmi + 16) = .B
    End With
    AreaOf hMonitor - 1, a
    MemLong(lpmi + 20) = a(0): MemLong(lpmi + 24) = a(1): MemLong(lpmi + 28) = a(2): MemLong(lpmi + 32) = a(3)
    MemLong(lpmi + 36) = -(hMonitor = 1)                                    ' MONITORINFOF_PRIMARY
    GetMonitorInfoW = 1
End Function
