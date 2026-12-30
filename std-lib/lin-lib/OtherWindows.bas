Attribute VB_Name = "OtherWindows"
' What the library does with the windows of other programs: AppActivate, the bytes and the help topics that SysInfo and the forms send there. Programs do
' not see these procedures (Internal=), Desktop.bas has the ones they call.
Option Explicit

Private Declare Function getpid Lib "libc.so.6" () As Long
Private mSent As Long              ' how many messages SendBytes gave

' The desktop's own viewer opens a help file. (It has no way to go to a topic.)
Public Sub ShowHelp(ByVal Owner As LongLong, ByVal File As String, ByVal Context As LongLong, Optional ByVal Pops As Boolean)
    Dim id As LongLong
    If File <> "" Then SysShell "xdg-open """ & File & """", 1, id
End Sub

' Gives the focus to the window with this title (else the first that starts with it, else the first that ends with it), or to a
' window of the process with this number, as Shell gives it. The window manager knows the windows and does it.
Public Sub GoToWindow(Title As Variant, Optional Wait As Variant)
    Dim list As WindowList, name As String, id As Long, doWait As Boolean, d As LongLong, number As Long, text As String
    If Not IsMissing(Wait) Then doWait = Wait
    WindowWanted Title, name, id
    d = SysKeyLayout()
    On Error GoTo Failed
    ListWindows d, list, name <> ""
    If doWait Then WaitForFocus d
    Activate d, Usable(d, list, list.Items(FindWindow(list, name, id)))
    SysKeyDone d
    Exit Sub
Failed:
    number = Err.Number: text = Err.Description
    SysKeyDone d
    Err.Raise number, , text
End Sub

' (The window manager gives the focus back to the window that waited.)
Public Sub HandBack(ByVal hWnd As LongLong)
End Sub

' The window that AppActivate would find by this title, 0 for none.
Public Function WindowNamed(ByVal Title As String) As LongLong
    Dim list As WindowList, d As LongLong
    If Title = "" Then Exit Function
    d = SysKeyLayout()
    On Error GoTo Done
    ListWindows d, list, True
    WindowNamed = list.Items(FindWindow(list, UCase$(Title), 0))
Done:
    SysKeyDone d
End Function

' Gives bytes to a window of a UBE program (XEvents.DataHere) in a property of that window, and waits until it has taken them away. False: it is not
' there, does not want them, or is silent for 5 seconds.
Public Function SendBytes(ByVal Window As LongLong, ByVal ID As LongLong, ByVal Address As LongLong, ByVal Bytes As Long) As Boolean
    Dim d As LongLong
    If Not WinOf(Window) Is Nothing Then
        Dim c(0 To 2) As LongLong
        c(0) = ID: c(1) = Bytes: c(2) = Address
        SendBytes = (Win32.SendMessageW(Window, 74, 0, VarPtr(c(0))) <> 0)
        Exit Function
    End If
    d = SysKeyLayout()
    SendBytes = GiveBytes(d, Window, ID, Address, Bytes)
    SysKeyDone d
End Function

Private Function GiveBytes(ByVal D As LongLong, ByVal Window As LongLong, ByVal ID As LongLong, ByVal Address As LongLong, ByVal Bytes As Long) As Boolean
    Dim v() As LongLong, i As Long, kind As LongLong, prop As LongLong, at As Long, n As Long, e(0 To 23) As LongLong, ends As LongLong
    Dim form As Long, count As LongLong, after As LongLong, data As LongLong, gotKind As LongLong
    kind = Named(D, "_UBE_DATA")
    n = Numbers(D, Window, "WM_PROTOCOLS", v)
    For i = 0 To n - 1
        If v(i) = kind Then Exit For
    Next
    If i = n Then Exit Function
    ' (a name for this message; names stay in the server, so there are not many)
    prop = Named(D, "_UBE_DATA_" & (getpid() Mod 1000) & "_" & (AtomicAdd(mSent, 1) And 15))
    Do
        n = IIf(Bytes - at > 200000, 200000, Bytes - at)
        XLib.XChangeProperty D, Window, prop, kind, 8, IIf(at = 0, 0, 2), Address + at, n       ' PropModeReplace, PropModeAppend
        at = at + n
    Loop While at < Bytes
    MemLong(VarPtr(e(0))) = 33                                            ' ClientMessage
    e(4) = Window: e(5) = kind: MemLong(VarPtr(e(6))) = 32
    e(7) = prop: e(8) = MemLong(VarPtr(ID)): e(9) = MemLong(VarPtr(ID) + 4): e(10) = Bytes
    XLib.XSendEvent D, Window, 0, 0, VarPtr(e(0))
    ends = SysMilliseconds() + 5000
    Do
        data = 0
        If XLib.XGetWindowProperty(D, Window, prop, 0, 0, 0, 0, gotKind, form, count, after, data) <> 0 Then Exit Function      ' (the window is gone)
        If data <> 0 Then XLib.XFree data
        If form = 0 Then GiveBytes = True: Exit Function
        If SysMilliseconds() > ends Then XLib.XDeleteProperty D, Window, prop: XLib.XSync D, 0: Exit Function
        i = 0
        SysWaitWhile VarPtr(i), 0, 2
    Loop
End Function

' What WM_COPYDATA had is read. W = -1: it is a copy.
Public Sub DataTaken(ByVal W As LongLong, ByVal L As LongLong)
    If W = -1 Then MemFree L
End Sub

' The windows of the desktop, the front one first.
Private Sub ListWindows(ByVal D As LongLong, ByRef List As WindowList, ByVal ByTitle As Boolean)
    Dim v() As LongLong, n As Long, k As Long
    If Dpy <> 0 Then XLib.XSync Dpy, 0                                    ' (what this program did with its own windows counts already)
    n = Numbers(D, RootOf(D), "_NET_CLIENT_LIST_STACKING", v)
    If n = 0 Then n = Numbers(D, RootOf(D), "_NET_CLIENT_LIST", v)
    AddOwn v, n
    If n = 0 Then RaiseNumber 5
    List.Count = n
    ReDim List.Items(0 To n - 1), List.Titles(0 To n - 1), List.Ids(0 To n - 1), List.Usable(0 To n - 1)
    For k = 0 To n - 1
        List.Items(k) = v(n - 1 - k)
        If ByTitle Then List.Titles(k) = UCase$(TitleOf(D, List.Items(k))) Else List.Ids(k) = ProcessOf(D, List.Items(k))
        List.Usable(k) = True
    Next
    ' a window with a modal dialog waits for it
    For k = 0 To n - 1
        BlockOwner D, List, List.Items(k)
    Next
End Sub

' The window manager needs a moment until it has a window that was just shown in its list: this thread's own ones stand in front then.
Private Sub AddOwn(V() As LongLong, ByRef N As Long)
    Dim w As WinData, i As Long, first As Long
    If Dpy = 0 Then Exit Sub
    first = N
    Set w = Root.FirstKid
    Do Until w Is Nothing
        If w.AtMapped And w.Managed Then
            For i = 0 To first - 1
                If V(i) = w.Handle Then Exit For
            Next
            If i = first Then
                If N = 0 Then ReDim V(0 To 0) Else ReDim Preserve V(0 To N)
                For i = N To first + 1 Step -1: V(i) = V(i - 1): Next      ' (the last one is the front one)
                V(first) = w.Handle
                N = N + 1
            End If
        End If
        Set w = w.NextKid
    Loop
End Sub

Private Sub BlockOwner(ByVal D As LongLong, ByRef List As WindowList, ByVal Dialog As LongLong)
    Dim v() As LongLong, o() As LongLong, i As Long, k As LongLong
    If Numbers(D, Dialog, "WM_TRANSIENT_FOR", o) = 0 Then Exit Sub
    For i = 0 To Numbers(D, Dialog, "_NET_WM_STATE", v) - 1
        If v(i) = Named(D, "_NET_WM_STATE_MODAL") Then
            For k = 0 To List.Count - 1
                If List.Items(k) = o(0) Then List.Usable(k) = False
            Next
        End If
    Next
End Sub

' The window itself, or the one it owns that can be used when it waits for its dialog.
Private Function Usable(ByVal D As LongLong, ByRef List As WindowList, ByVal Window As LongLong) As LongLong
    Dim k As LongLong, i As LongLong, o() As LongLong
    For k = 0 To List.Count - 1
        If List.Items(k) = Window Then Exit For
    Next
    Do Until List.Usable(k)
        For i = 0 To List.Count - 1
            If Numbers(D, List.Items(i), "WM_TRANSIENT_FOR", o) > 0 Then If o(0) = List.Items(k) Then Exit For
        Next
        If i = List.Count Then RaiseNumber 5
        k = i
    Loop
    Usable = List.Items(k)
End Function

' Waits until this program has the focus; not when it has no window that could get it.
Private Sub WaitForFocus(ByVal D As LongLong)
    Dim list As WindowList, k As LongLong, me_ As Long, isThere As Boolean
    me_ = getpid()
    ListWindows D, list, False
    For k = 0 To list.Count - 1
        isThere = isThere Or (list.Ids(k) = me_ And list.Usable(k))
    Next
    If Not isThere Then Exit Sub
    Do While ProcessOf(D, FrontOf(D)) <> me_
        SysDoEvents
        k = 0
        If SysWaitWhile(VarPtr(k), 0, 10) Then Exit Do
    Loop
End Sub

' Asks the window manager and waits a moment until it has done it, so that keys sent now go there. A window of this program has the focus after that,
' before the messages are read: Screen.ActiveForm says so in the next statement.
Private Sub Activate(ByVal D As LongLong, ByVal Window As LongLong)
    Dim e(0 To 23) As LongLong, ends As LongLong, k As Long, w As WinData
    MemLong(VarPtr(e(0))) = 33                                            ' ClientMessage
    e(4) = Window: e(5) = Named(D, "_NET_ACTIVE_WINDOW"): MemLong(VarPtr(e(6))) = 32
    e(7) = 2                                                              ' (asked for by the user, as a taskbar does)
    XLib.XSendEvent D, RootOf(D), 0, &H180000, VarPtr(e(0))
    ends = SysMilliseconds() + 1000
    Do While FrontOf(D) <> Window And SysMilliseconds() < ends
        XLib.XSync D, 0
        k = 0
        SysWaitWhile VarPtr(k), 0, 10
    Loop
    Set w = WinOf(Window)
    If w Is Nothing Then Exit Sub
    If FrontOf(D) <> Window Or (w.Style And &H8000000) <> 0 Then Exit Sub
    FocusAsked = SysMilliseconds()
    WinPos.Activate w, False, True
End Sub

Private Function FrontOf(ByVal D As LongLong) As LongLong
    Dim v() As LongLong
    If Numbers(D, RootOf(D), "_NET_ACTIVE_WINDOW", v) > 0 Then FrontOf = v(0)
End Function

Private Function ProcessOf(ByVal D As LongLong, ByVal Window As LongLong) As Long
    Dim v() As LongLong
    If Window = 0 Then Exit Function
    If Numbers(D, Window, "_NET_WM_PID", v) > 0 Then ProcessOf = v(0)
End Function

Private Function TitleOf(ByVal D As LongLong, ByVal Window As LongLong) As String
    TitleOf = TextOf(D, Window, "_NET_WM_NAME")
    If TitleOf = "" Then TitleOf = TextOf(D, Window, "WM_NAME")
End Function

Private Function RootOf(ByVal D As LongLong) As LongLong
    RootOf = XLib.XRootWindow(D, XLib.XDefaultScreen(D))
End Function

Private Function Named(ByVal D As LongLong, ByVal Name As String) As LongLong
    Dim b As LongLong, n As LongLong
    b = Utf8Of(Name, n)
    Named = XLib.XInternAtom(D, b, 0)
    MemFree b
End Function

' A property made of whole numbers; gives how many.
Private Function Numbers(ByVal D As LongLong, ByVal Window As LongLong, ByVal Name As String, V() As LongLong) As Long
    Dim kind As LongLong, form As Long, n As LongLong, after As LongLong, data As LongLong
    If XLib.XGetWindowProperty(D, Window, Named(D, Name), 0, 65536, 0, 0, kind, form, n, after, data) <> 0 Then Exit Function
    If form = 32 And n > 0 Then
        ReDim V(0 To n - 1)
        MemCopy VarPtr(V(0)), data, n * 8
        Numbers = n
    End If
    If data <> 0 Then XLib.XFree data
End Function

' A property made of text: UTF-8, or Latin-1 when it says so.
Private Function TextOf(ByVal D As LongLong, ByVal Window As LongLong, ByVal Name As String) As String
    Dim kind As LongLong, form As Long, n As LongLong, after As LongLong, data As LongLong, i As LongLong
    If XLib.XGetWindowProperty(D, Window, Named(D, Name), 0, 65536, 0, 0, kind, form, n, after, data) <> 0 Then Exit Function
    If form = 8 Then
        If kind = 31 Then                                                 ' XA_STRING
            For i = 0 To n - 1: TextOf = TextOf & ChrW$(MemByte(data + i)): Next
        Else
            TextOf = Utf16Of(data)
        End If
    End If
    If data <> 0 Then XLib.XFree data
End Function
