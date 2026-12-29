Attribute VB_Name = "Embeds"
' A window of one module (a program, a component) inside a window of another: an ActiveX control in its place on a form. (compiler/DESIGN.md
' "Hosting ActiveX controls") Each module knows only its own windows. The guest is a child of the other's window for the X server; in its own
' module it is a top window with a sheet of its own (WinData.Host is the window it is in), which the window manager never sees. What Windows does
' for the windows of all modules of a thread together is asked for here: the modules tell each other through Partners.
' The mouse comes to the module that has the window under it. The keys stay with the top window, so its module gets them: its FocusWnd can be a
' window of another module, as in every module between the two; all others have 0 there.
Option Explicit

Public Enum Questions
    AskIs = 1                     ' is it yours? (A = 1: a guest is about to come into it, 2: it has left)
    AskSend                       ' SendMessage: A the message, B and C its parameters
    AskParent
    AskLong                       ' GetWindowLongPtr: A which
    AskPlace                      ' where its client area starts on the screen, to A; gives 1 while it is shown and enabled with all it is in
    AskSeen                       ' IsWindowVisible
    AskRect                       ' GetWindowRect: to A
    AskTop                        ' the top window that it is in
    AskFocus                      ' SetFocus
    AskTake                       ' the focus goes to the guest A, or something in it: gives what had it, -1: it cannot
    AskActivate                   ' the mouse was pressed in a guest of it
    TellLose                      ' (to all) the focus goes to A: whoever had it for a guest has it no more
    TellKeys                      ' (to all) the state of the keys at A, the text number B is the one at C
End Enum

Private PerThread mHosts() As LongLong       ' the windows here that have guests
Private PerThread mHostCount As Long

' The module of this thread that has the window hWnd answers. False: no other has it.
Public Function AskOwner(ByVal What As Questions, ByVal hWnd As LongLong, Optional ByVal A As LongLong, Optional ByVal B As LongLong, _
    Optional ByVal C As LongLong, Optional ByRef Result As LongLong) As Boolean
    Dim q(0 To 5) As LongLong, p As LongLong
    If hWnd = 0 Then Exit Function
    q(0) = What: q(1) = hWnd: q(2) = A: q(3) = B: q(4) = C
    p = NextPartner(0)
    Do While p <> 0
        If AskPartner(p, 8, VarPtr(q(0))) = 1 Then Result = q(5): AskOwner = True: Exit Function
        p = NextPartner(p)
    Loop
End Function

Public Sub TellOthers(ByVal What As Questions, ByVal A As LongLong, Optional ByVal B As LongLong, Optional ByVal C As LongLong)
    Dim q(0 To 5) As LongLong, p As LongLong, k As Long
    q(0) = What: q(2) = A: q(3) = B: q(4) = C
    p = NextPartner(0)
    Do While p <> 0
        k = AskPartner(p, 8, VarPtr(q(0)))
        p = NextPartner(p)
    Loop
End Sub

' Another module asks: the numbers at P are the question, the window, A, B, C and the answer. 1: the window is here.
Public Function Answer(ByVal P As LongLong) As Long
    Dim w As WinData, h As LongLong, a As LongLong, b As LongLong, c As LongLong, r As LongLong, x As Long, y As Long
    h = MemLongLong(P + 8): a = MemLongLong(P + 16): b = MemLongLong(P + 24): c = MemLongLong(P + 32)
    Select Case MemLong(P)
    Case TellLose: Lose a: Exit Function
    Case TellKeys: KeysThere a, b, c: Exit Function
    End Select
    Set w = WinOf(h)
    If w Is Nothing Then Exit Function
    Answer = 1
    Select Case MemLong(P)
    Case AskIs
        If a <> 0 Then w.HasGuest = (a = 1): KeepHost w
        If a = 1 Then XLib.XSync Dpy, 0                                   ' (the server must know the window before the guest comes)
        r = 1
    Case AskSend: r = SendTo(w, a, b, c)
    Case AskParent: r = Win32.GetParent(h)
    Case AskLong: r = Win32.GetWindowLongPtrW(h, a)
    Case AskPlace
        ClientPlace w, x, y
        MemLong(a) = x: MemLong(a + 4) = y
        If IsUsable(w) Then r = 1
    Case AskSeen: r = Win32.IsWindowVisible(h)
    Case AskRect: r = Win32.GetWindowRect(h, a)
    Case AskTop: r = Win32.GetAncestor(h, 2)
    Case AskFocus: r = FocusOn(h)
    Case AskTake: r = TakeFor(w, a)
    Case AskActivate
        Set w = TopOf(w)
        If w.Host <> 0 Then
            AskOwner AskActivate, w.Host
        ElseIf (w.Style And &H8000000) = 0 Then
            Activate w, True
        End If
    End Select
    MemLongLong(P + 40) = r
End Function

' Where the window that the guest w is in starts on the screen. False: that window is hidden or disabled, or in one that is.
Public Function HostPlace(ByVal w As WinData, ByRef X As Long, ByRef Y As Long) As Boolean
    Dim p(0 To 1) As Long, r As LongLong
    AskOwner AskPlace, w.Host, VarPtr(p(0)), 0, 0, r
    X = p(0): Y = p(1)
    HostPlace = (r = 1)
End Function

Private Function IsUsable(ByVal w As WinData) As Boolean
    Dim x As Long, y As Long
    Do While (w.Style And &H38000000) = &H10000000                        ' shown, not disabled, not minimized
        If w.Host <> 0 Then IsUsable = HostPlace(w, x, y): Exit Function
        If w.Parent = 0 Then IsUsable = True: Exit Function
        Set w = WinOf(w.Parent)
    Loop
End Function

' W has a guest from now on, or no more.
Private Sub KeepHost(ByVal w As WinData)
    Dim i As Long
    For i = mHostCount - 1 To 0 Step -1
        If mHosts(i) = w.Handle Or WinOf(mHosts(i)) Is Nothing Then mHostCount = mHostCount - 1: mHosts(i) = mHosts(mHostCount)
    Next
    If Not w.HasGuest Then Exit Sub
    If mHostCount Mod 16 = 0 Then ReDim Preserve mHosts(0 To mHostCount + 15)
    mHosts(mHostCount) = w.Handle
    mHostCount = mHostCount + 1
End Sub

' What the guests cover of the top window w: its own picture must not go there, as that would be drawn over them.
Public Sub FindCovered(ByVal w As WinData)
    Dim i As Long, k As WinData, a As RectList
    If mHostCount > 0 Then
        For i = 0 To mHostCount - 1
            Set k = WinOf(mHosts(i))
            If Not k Is Nothing Then
                If TopOf(k) Is w Then
                    If a Is Nothing Then Set a = New RectList
                    a.AddList AreaOf(k, PART_ALL)
                End If
            End If
        Next
    End If
    Set w.Covered = a
End Sub

' The window hWnd of another module is in the window P at any depth.
Public Function IsBelow(ByVal P As LongLong, ByVal hWnd As LongLong) As Boolean
    Do While hWnd <> 0
        If (Win32.GetWindowLongPtrW(hWnd, -16) And &H40000000) = 0 Then Exit Function
        hWnd = Win32.GetParent(hWnd)
        If hWnd = P Then IsBelow = hWnd <> 0: Exit Function
    Loop
End Function

' ---------------------------------------------------------------- the focus

' The focus goes to hWnd, in a guest of w.
Private Function TakeFor(ByVal w As WinData, ByVal hWnd As LongLong) As LongLong
    Dim t As WinData, old As WinData, was As LongLong
    TakeFor = -1
    Set t = w
    Do
        If (t.Style And &H28000000) <> 0 Then Exit Function               ' minimized, disabled
        If t.Parent = 0 Then Exit Do
        Set t = WinOf(t.Parent)
    Loop
    If t.Host <> 0 Then
        AskOwner AskTake, t.Host, hWnd, 0, 0, was
        If was = -1 Then Exit Function
        FocusWnd = hWnd
    Else
        If t.Handle <> ActiveTop Then
            Activate t, False
            If ActiveTop <> t.Handle Then Exit Function
        End If
        SettleComposition
        was = FocusWnd
        Set old = WinOf(was)
        FocusWnd = hWnd
        If Not old Is Nothing Then SendTo old, 8, hWnd, 0                 ' WM_KILLFOCUS
        If FocusWnd = hWnd Then TellOthers TellLose, hWnd
    End If
    If FocusWnd = hWnd Then TakeFor = was
End Function

' (A form or a box of this module keeps it: that one is not in a window of another.)
Private Sub Lose(ByVal hWnd As LongLong)
    Dim old As WinData
    If FocusWnd = 0 Or FocusWnd = hWnd Then Exit Sub
    Set old = WinOf(FocusWnd)
    If old Is Nothing Then FocusWnd = 0: Exit Sub
    If TopOf(old).Host = 0 Then Exit Sub
    FocusWnd = 0
    SendTo old, 8, hWnd, 0
End Sub

' SetParent to a window of another module, or away from one: w leaves the place where it is.
Public Sub LeaveHost(ByVal w As WinData)
    Dim f As WinData
    If w.Host = 0 Then Exit Sub
    Set f = WinOf(FocusWnd)
    If Not f Is Nothing Then If TopOf(f) Is w Then FocusOn 0
End Sub
