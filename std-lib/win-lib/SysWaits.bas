Attribute VB_Name = "SysWaits"
' What happens while the program waits for a call into another process (IMessageFilter), measured in m163: clicks and keys are thrown away. When
' the call has lasted for App.OleRequestPendingTimeout, one brings up a box. A program that refuses the call is asked again until
' App.OleServerBusyTimeout has passed; then comes a box, or an error with App.OleServerBusyRaiseError.
Option Explicit

Private Declare Function CoRegisterMessageFilter Lib "ole32" (ByVal lpMessageFilter As LongPtr, ByVal lplpMessageFilter As LongPtr) As Long
Private Declare Function MessageBoxW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpText As LongPtr, ByVal lpCaption As LongPtr, ByVal uType As Long) As Long

Private Const E_NOINTERFACE As Long = &H80004002
Private Const IID_TAIL As LongLong = &H46000000000000C0^

Private Type OleUiBusy
    cbStruct As Long
    dwFlags As Long
    hWndOwner As LongPtr
    lpszCaption As LongPtr
    lpfnHook As LongPtr
    lCustData As LongPtr
    hInstance As LongPtr
    lpszTemplate As LongPtr
    hResource As LongPtr
    hTask As LongPtr
    lphWndDialog As LongPtr
End Type

Private Table(0 To 5) As LongLong
Private This1(0 To 0) As LongLong
Private PerThread Shown As Long            ' 1: the thread's box is open
Private PerThread Patience As Long         ' how much longer than the timeout the refused call may last, as somebody said Retry
Private PerThread LastTicks As Long

' For the thread that has just entered COM.
Public Sub WaitsReady()
    Dim hr As Long
    Table(0) = AddressOf FilterQuery: Table(1) = AddressOf FilterCount: Table(2) = AddressOf FilterCount
    Table(3) = AddressOf FilterIncoming: Table(4) = AddressOf FilterRefused: Table(5) = AddressOf FilterPending
    This1(0) = VarPtr(Table(0))
    hr = CoRegisterMessageFilter(VarPtr(This1(0)), 0)
End Sub

Public Function FilterQuery(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    MemLongLong(Out) = 0
    FilterQuery = E_NOINTERFACE
    If MemLongLong(Iid + 8) <> IID_TAIL Then Exit Function
    If MemLongLong(Iid) <> 0 And MemLongLong(Iid) <> 22 Then Exit Function
    MemLongLong(Out) = This
    FilterQuery = 0
End Function

Public Function FilterCount(ByVal This As LongLong) As Long
    FilterCount = 2
End Function

' Calls from others are always taken.
Public Function FilterIncoming(ByVal This As LongLong, ByVal Kind As Long, ByVal Task As LongLong, ByVal Ticks As Long, ByVal Info As LongLong) As Long
End Function

' The other program refused the call. The milliseconds until it is asked again (100 at least), -1: the call fails.
Public Function FilterRefused(ByVal This As LongLong, ByVal Task As LongLong, ByVal Ticks As Long, ByVal Why As Long) As Long
    Dim since As LongLong
    FilterRefused = 100
    If Ticks < LastTicks Then Patience = 0
    LastTicks = Ticks
    If Ticks - Patience < AppNumber(APP_BUSYTIME) Or Shown <> 0 Then Exit Function
    If AppNumber(APP_BUSYRAISE) <> 0 Then FilterRefused = -1: Exit Function
    since = SysMilliseconds()
    If Ask(APP_BUSYTEXT, APP_BUSYTITLE, Task, 0) = 2 Then FilterRefused = -1
    Patience = Ticks + CLng(SysMilliseconds() - since)
    LastTicks = Patience
End Function

' A message came while the call lasts. 2: Windows goes on waiting, and deals with it as it does by itself.
Public Function FilterPending(ByVal This As LongLong, ByVal Task As LongLong, ByVal Ticks As Long, ByVal Kind As Long) As Long
    Dim rc As Long, any As Boolean, opened As Long
    FilterPending = 2
    If ProjectCarried Then
        ' (that may be the ring of a call from another thread: this one waits, and so it serves. Who waits for it may be what the other program waits for)
        opened = CarryOpen
        CarryOpen = 0
        CarryServe
        CarryOpen = opened
    End If
    If Ticks < AppNumber(APP_PENDINGTIME) Or Shown <> 0 Then Exit Function
    If Thrown(513, 513) Then any = True                                    ' WM_LBUTTONDOWN, WM_RBUTTONDOWN, WM_MBUTTONDOWN
    If Thrown(516, 516) Then any = True
    If Thrown(519, 519) Then any = True
    If Thrown(161, 161) Then any = True                                    ' WM_NCLBUTTONDOWN
    If Thrown(256, 256) Then any = True                                    ' WM_KEYDOWN, WM_SYSKEYDOWN
    If Thrown(260, 260) Then any = True
    If any Then rc = Ask(APP_PENDINGTEXT, APP_PENDINGTITLE, Task, 1)       ' BZ_DISABLECANCELBUTTON
End Function

' Messages of these numbers are taken out of the thread's queue; was there one?
Private Function Thrown(ByVal First As Long, ByVal Last As Long) As Boolean
    Dim m(0 To 5) As LongLong
    Do While Win32.PeekMessageW(VarPtr(m(0)), 0, First, Last, 1) <> 0
        Thrown = True
    Loop
End Function

' The box with the program's own text, or Windows' one that can switch to the other program. 2: Cancel.
Private Function Ask(ByVal TextAt As Long, ByVal TitleAt As Long, ByVal Task As LongLong, ByVal Flags As Long) As Long
    Dim b As OleUiBusy, text As String, title As String, h As LongLong, p As LongLong
    Shown = 1
    text = AppText(TextAt)
    title = AppText(TitleAt)
    If text = "" Then
        If SysLoadLibrary("oledlg.dll", h) = 0 Then p = SysProcAddress(h, "OleUIBusyW", 0)
        If p <> 0 Then
            b.cbStruct = LenB(b)
            b.dwFlags = Flags
            b.hWndOwner = Win32.GetActiveWindow()
            b.lpszCaption = StrPtr(title)
            b.hTask = Task
            Ask = ComCall(p, -1, VarPtr(b))
        End If
    Else
        Ask = MessageBoxW(Win32.GetActiveWindow(), StrPtr(text), StrPtr(title), 48) And 0      ' MB_ICONEXCLAMATION
    End If
    Shown = 0
End Function
