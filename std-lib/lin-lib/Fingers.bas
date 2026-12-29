Attribute VB_Name = "Fingers"
' Fingers and pens as the X server tells of them (the X Input Extension 2.2, touchpads' pinching 2.4), made into Windows' messages for Touches. The
' forms' connection (libX11) does not ask for them: one of its own (XWire) does, from the first form on, and only in programs that have such events.
' For a window whose fingers are asked for, the server makes no mouse of them any more; so what the program does not deal with comes back to this
' module (WinProc.PlainProc), which plays the mouse through the XTEST extension. A pen moves the mouse by itself: it is only kept from the program
' while the program deals with the pen.
Option Explicit

Private Const PEN_ID As Long = 60000                 ' + the device's number
Private Const SLACK As Long = 10                     ' so far a finger may move before it is the mouse, where two fingers mean something else

Private Type Finger
    Id As Long
    Window As LongLong
    X As Long
    Y As Long
    Force As Single
    IsPosted As Boolean                              ' its last move is on the way; the next one waits until the program has seen that
    IsLate As Boolean                                ' it moved since
End Type
Private Type Pen
    Device As Long
    Axis As Long                                     ' the number of the value that is the pressure
    Low As Double
    High As Double
    Force As Single                                  ' the last one: an event tells only of what changed
End Type
Private Enum MouseStates
    MouseNone
    MouseWaits                                       ' a finger is down, and a second one may come
    MouseDown
    MousePinch                                       ' two fingers
End Enum

Private PerThread mWire As XWire
Private PerThread mIsTried As Boolean
Private PerThread mL() As Long
Private PerThread mInput As Long                     ' the extensions' numbers
Private PerThread mTest As Long
Private PerThread mPads As Boolean                   ' the server tells of touchpads
Private PerThread mPressure As Long                  ' the atom of "Abs Pressure"
Private PerThread mFingers() As Finger
Private PerThread mCount As Long
Private PerThread mPens() As Pen
Private PerThread mPenCount As Long
Private PerThread mStroke As Long                    ' counts the times that a pen went down
Private PerThread mTaken(0 To 15) As Boolean         ' of the last strokes: the program deals with it
Private PerThread mPenId As Long                     ' the pen that is down, 0 for none
Private PerThread mPenFrom As Long                   ' the server's time when the last stroke began and ended
Private PerThread mPenTo As Long
Private PerThread mState As MouseStates
Private PerThread mFirst As Long                     ' the finger that is the mouse, or the first of two
Private PerThread mSecond As Long
Private PerThread mX(0 To 1) As Long
Private PerThread mY(0 To 1) As Long
Private PerThread mWindow As LongLong                ' where the first one went down
Private PerThread mInfo(0 To 6) As LongLong          ' GESTUREINFO
Private PerThread mAngle As Double
Private PerThread mTurned As Double                  ' degrees with the clock since the two began

' A top window is there: its fingers and pens are wanted.
Public Sub WatchFingers(ByVal w As WinData)
    If mWire Is Nothing Then
        If mIsTried Then Exit Sub
        mIsTried = True
        If Not Connected() Then Exit Sub
    End If
    XLib.XSync Dpy, 0                                ' (the other connection has to know the window)
    Choose1 w.Handle, 1, IIf(mPads, &H381C0000, &H1C0000)       ' all master devices: TouchBegin, TouchUpdate, TouchEnd; the pinches
    ChoosePens w
End Sub

Private Function Connected() As Boolean
    Dim w As XWire, r As LongLong, isGood As Boolean, e As Long
    Set w = New XWire
    If Not w.Dial() Then Exit Function
    Set mWire = w
    ReDim mL(0 To 15)
    XServer.EndsWith w.Fd
    mInput = Extension("XInputExtension"): mTest = Extension("XTEST")
    If mInput <> 0 Then
        mL(1) = 2 + 4 * 65536
        w.Request mInput, 47, mL, 2                  ' XIQueryVersion
        r = w.Answer()
        If r <> 0 Then
            e = MemInteger(r + 10)
            isGood = MemInteger(r + 8) > 2 Or (MemInteger(r + 8) = 2 And e >= 2)
            mPads = MemInteger(r + 8) > 2 Or e >= 4
            MemFree r
        End If
    End If
    If Not isGood Then Set mWire = Nothing: Exit Function
    PutText "Abs Pressure", 2
    w.Request 16, 0, mL, 5                           ' InternAtom
    r = w.Answer()
    If r <> 0 Then mPressure = MemLong(r + 8): MemFree r
    Choose1 w.Root, 0, &H800                         ' all devices: HierarchyChanged
    FindPens
    TouchFd = w.Fd + 1
    TouchProc = AddressOf Asked
    Connected = True
End Function

Private Sub PutText(ByVal Text As String, ByVal At As Long)
    Dim i As Long
    mL(1) = Len(Text)
    mL(At + (Len(Text) - 1) \ 4) = 0
    For i = 1 To Len(Text)
        MemByte(VarPtr(mL(At)) + i - 1) = Asc(Mid$(Text, i, 1))
    Next
End Sub

' An extension's number, 0 when the server does not have it.
Private Function Extension(ByVal Name As String) As Long
    Dim r As LongLong
    PutText Name, 2
    mWire.Request 98, 0, mL, 2 + (Len(Name) + 3) \ 4             ' QueryExtension
    r = mWire.Answer()
    If r = 0 Then Exit Function
    If MemByte(r + 8) <> 0 Then Extension = MemByte(r + 9)
    MemFree r
End Function

' XISelectEvents
Private Sub Choose1(ByVal Window As Long, ByVal Device As Long, ByVal Mask As Long)
    mL(1) = Window: mL(2) = 1: mL(3) = Device + 65536: mL(4) = Mask
    mWire.Request mInput, 46, mL, 5
End Sub

Private Sub ChoosePens(ByVal w As WinData)
    Dim i As Long
    If Not TakesPens() Then Exit Sub
    For i = 0 To mPenCount - 1
        Choose1 w.Handle, mPens(i).Device, &H70      ' ButtonPress, ButtonRelease, Motion
    Next
End Sub

Private Function TakesPens() As Boolean
    If [@Handled]("Visual", "TouchDown") Then
        TakesPens = True
    ElseIf [@Handled]("Visual", "TouchMove") Then
        TakesPens = True
    ElseIf [@Handled]("Visual", "TouchUp") Then
        TakesPens = True
    End If
End Function

Private Function TakesPinches() As Boolean
    If [@Handled]("Visual", "Zoom") Then
        TakesPinches = True
    ElseIf [@Handled]("Visual", "Rotate") Then
        TakesPinches = True
    End If
End Function

' Which devices are pens: those with a pressure that are no touch screens.
Private Sub FindPens()
    Dim r As LongLong, p As LongLong, n As Long, k As Long, one As Pen, isPen As Boolean, isTouch As Boolean, use As Long
    mPenCount = 0
    If Not TakesPens() Then Exit Sub
    mL(1) = 0
    mWire.Request mInput, 48, mL, 2                  ' XIQueryDevice, all
    r = mWire.Answer()
    If r = 0 Then Exit Sub
    p = r + 32
    For n = 1 To MemInteger(r + 8)
        one.Device = MemInteger(p): use = MemInteger(p + 2)
        k = MemInteger(p + 6)
        p = p + 12 + ((MemInteger(p + 8) + 3) And Not 3)
        isPen = False: isTouch = False
        For k = 1 To k
            If MemInteger(p) = 8 Then isTouch = True
            If MemInteger(p) = 2 And MemLong(p + 8) = mPressure Then
                isPen = True
                one.Axis = MemInteger(p + 6): one.Low = Fixed(p + 12): one.High = Fixed(p + 20)
            End If
            p = p + (MemInteger(p + 2) And 65535) * 4
        Next
        If isPen And Not isTouch And use = 3 Then    ' a slave pointer
            ReDim Preserve mPens(0 To mPenCount)
            mPens(mPenCount) = one
            mPenCount = mPenCount + 1
        End If
    Next
    MemFree r
End Sub

' FP3232: the whole part, then the rest as an unsigned Long
Private Function Fixed(ByVal At As LongLong) As Double
    Fixed = MemLong(At) + (MemLong(At + 4) And &HFFFFFFFF^) / 4294967296#
End Function

' ---------------------------------------------------------------- what comes

' What the other modules ask (XEvents.TouchProc), by Msg:
' 0: look what the server has told; 1: the same, after all that belongs to a button that the forms' connection told of; 2: the pen's stroke at the
' server's time A, 0 for none; 3: is stroke A the program's own?; 581 to 583: nothing dealt with this message.
Private Function Asked(ByVal hWnd As LongLong, ByVal Msg As Long, ByVal A As LongLong, ByVal B As LongLong) As LongLong
    Select Case Msg
    Case 0: TakeEvents
    Case 1: If mPenCount > 0 Then mWire.HasFailed -1: TakeEvents
    Case 2
        If mStroke > 0 Then If Not IsBefore(A, mPenFrom) Then If mPenId <> 0 Or Not IsBefore(mPenTo, A) Then Asked = mStroke
    Case 3: Asked = -mTaken(A And 15)
    Case Else: Plain hWnd, Msg, A, PlaceIn(B, 0), PlaceIn(B, 16)
    End Select
End Function

' Of two times of the server, which are 32 bits and begin again after 49 days.
Private Function IsBefore(ByVal A As LongLong, ByVal B As LongLong) As Boolean
    IsBefore = ((B - A - 1) And &HFFFFFFFF^) < &H7FFFFFFF^
End Function

Private Sub TakeEvents()
    Dim e As LongLong, again As Boolean, w As WinData
    Do
        again = False
        Do
            e = mWire.NextEvent()
            If e = 0 Then Exit Do
            If (MemByte(e) And 127) = 35 And MemByte(e + 1) = mInput Then
                Select Case MemInteger(e + 8)
                Case 11: again = True                ' HierarchyChanged
                Case 18, 19, 20: FingerEvent e
                Case 4, 5, 6: PenEvent e
                Case 27, 28, 29: PadEvent e
                End Select
            End If
        Loop
        If again Then
            FindPens
            Set w = Root.FirstKid
            Do Until w Is Nothing
                If w.Managed Then ChoosePens w
                Set w = w.NextKid
            Loop
        End If
    Loop While again
    If mWire.IsOver Then TouchFd = 0
End Sub

Private Function ScreenX(ByVal E As LongLong) As Long
    ScreenX = Int(MemLong(E + 32) / 65536) - OriginX
End Function

Private Function ScreenY(ByVal E As LongLong) As Long
    ScreenY = Int(MemLong(E + 36) / 65536) - OriginY
End Function

Private Function IndexOf(ByVal Id As Long) As Long
    For IndexOf = 0 To mCount - 1
        If mFingers(IndexOf).Id = Id Then Exit Function
    Next
    IndexOf = -1
End Function

Private Sub Remove(ByVal At As Long)
    mCount = mCount - 1
    mFingers(At) = mFingers(mCount)
End Sub

' A finger or pen goes down. Main: it is the only finger. Gives its window, Nothing when it does not count.
Private Function Begins(ByVal Id As Long, ByVal E As LongLong, ByVal Main As Boolean, ByVal Force As Single) As WinData
    Dim f As Finger, w As WinData
    Set w = WindowAt(ScreenX(E), ScreenY(E), WinOf(MemLong(E + 24) And &HFFFFFFFF^))
    If w Is Nothing Then Exit Function
    f.Id = Id: f.Window = w.Handle: f.X = ScreenX(E): f.Y = ScreenY(E): f.Force = Force
    ReDim Preserve mFingers(0 To mCount)
    mFingers(mCount) = f
    mCount = mCount + 1
    Set Begins = w
    If (w.Style And &H8000000) <> 0 Then             ' (a disabled window: the mouse shows what the program waits for)
        If Id < PEN_ID Then Plain w.Handle, 582, Id + IIf(Main, &H20000000, 0), f.X, f.Y
    Else
        Post w.Handle, 582, Id + IIf(Main, &H20040000, &H40000), TwoWords(f.X, f.Y)      ' WM_POINTERDOWN, POINTER_FLAG_INCONTACT, _PRIMARY
    End If
End Function

Private Sub Moves(ByVal At As Long, ByVal E As LongLong, ByVal Force As Single)
    Dim x As Long, y As Long
    If At < 0 Then Exit Sub
    x = ScreenX(E): y = ScreenY(E)
    If x = mFingers(At).X And y = mFingers(At).Y And Force = mFingers(At).Force Then Exit Sub
    mFingers(At).X = x: mFingers(At).Y = y: mFingers(At).Force = Force
    If mFingers(At).IsPosted Then mFingers(At).IsLate = True Else TellMove At
End Sub

Private Sub TellMove(ByVal At As Long)
    mFingers(At).IsPosted = True: mFingers(At).IsLate = False
    Post mFingers(At).Window, 581, mFingers(At).Id + &H40000, TwoWords(mFingers(At).X, mFingers(At).Y)      ' WM_POINTERUPDATE
End Sub

' The program has seen a finger's last message: the next one may go.
Private Sub Seen(ByVal Id As Long)
    Dim i As Long
    i = IndexOf(Id)
    If i < 0 Then Exit Sub
    mFingers(i).IsPosted = False
    If mFingers(i).IsLate Then TellMove i
End Sub

Private Sub Ends(ByVal At As Long, ByVal E As LongLong)
    If At < 0 Then Exit Sub
    If mFingers(At).IsLate Then TellMove At
    Post mFingers(At).Window, 583, mFingers(At).Id, TwoWords(ScreenX(E), ScreenY(E))         ' WM_POINTERUP
    Remove At
End Sub

Private Sub FingerEvent(ByVal E As LongLong)
    Dim id As Long, i As Long, isMain As Boolean
    id = (MemLong(E + 16) And &H7FFFFFFF) Mod 50000 + 1
    Select Case MemInteger(E + 8)
    Case 18
        isMain = True
        For i = 0 To mCount - 1
            If mFingers(i).Id < PEN_ID Then isMain = False
        Next
        Begins id, E, isMain, 0
    Case 19: Moves IndexOf(id), E, 0
    Case 20: Ends IndexOf(id), E
    End Select
End Sub

' Its tip is button 1; the buttons on it are the mouse's others.
Private Sub PenEvent(ByVal E As LongLong)
    Dim i As Long, id As Long, force As Single, p As LongLong, n As Long, k As Long, at As Long
    For i = 0 To mPenCount - 1
        If mPens(i).Device = MemInteger(E + 10) Then Exit For
    Next
    If i = mPenCount Then Exit Sub
    id = PEN_ID + mPens(i).Device
    at = IndexOf(id)
    force = mPens(i).Force
    ' the values that changed: a mask, then a FP3232 for each bit of it
    p = E + 80 + MemInteger(E + 48) * 4
    n = mPens(i).Axis
    If n < MemInteger(E + 50) * 32 Then
        If (MemByte(p + n \ 8) And 2 ^ (n And 7)) <> 0 Then
            For n = 0 To n - 1
                If (MemByte(p + n \ 8) And 2 ^ (n And 7)) <> 0 Then k = k + 1
            Next
            If mPens(i).High > mPens(i).Low Then force = (Fixed(p + MemInteger(E + 50) * 4 + k * 8) - mPens(i).Low) / (mPens(i).High - mPens(i).Low)
        End If
    End If
    mPens(i).Force = force
    Select Case MemInteger(E + 8)
    Case 4
        If MemLong(E + 16) <> 1 Or at >= 0 Then Exit Sub
        If Begins(id, E, False, force) Is Nothing Then Exit Sub
        mStroke = mStroke + 1
        mTaken(mStroke And 15) = True                ' until it comes back to Plain
        mPenId = id: mPenFrom = MemLong(E + 12)
        If (WinOf(mFingers(mCount - 1).Window).Style And &H8000000) <> 0 Then mTaken(mStroke And 15) = False
    Case 5
        If MemLong(E + 16) <> 1 Then Exit Sub
        Ends at, E
        If mPenId = id Then mPenId = 0: mPenTo = MemLong(E + 12)
    Case 6: Moves at, E, force
    End Select
End Sub

' For Touches: is it a pen, and how hard does it press (0 to 1, 0 when it does not say)?
Public Sub AboutFinger(ByVal Id As Long, ByRef IsPen As Boolean, ByRef Force As Single)
    Dim i As Long
    IsPen = Id >= PEN_ID
    i = IndexOf(Id)
    If i >= 0 Then Force = mFingers(i).Force
    Seen Id
End Sub

' ---------------------------------------------------------------- what the program leaves

Private Sub Plain(ByVal hWnd As LongLong, ByVal Msg As Long, ByVal W As LongLong, ByVal X As Long, ByVal Y As Long)
    Dim id As Long, i As Long
    id = W And 65535
    Seen id
    If id >= PEN_ID Then
        If Msg = 582 Then mTaken(mStroke And 15) = False
        Exit Sub
    End If
    If Msg = 582 Then
        If (W And &H20000000) <> 0 Then
            If mState = MouseDown Then Play 5, 1, mX(0), mY(0)
            mFirst = id: mWindow = hWnd: mX(0) = X: mY(0) = Y
            mState = MouseWaits
            If Not TakesPinches() Then Press
        ElseIf mState = MouseWaits Then
            mSecond = id: mX(1) = X: mY(1) = Y
            mState = MousePinch
            StartPinch mWindow
            TellPinch 1, Spread(), 0
        End If
        Exit Sub
    End If
    If mState = MouseNone Then Exit Sub
    If id = mSecond And mState = MousePinch Then i = 1 Else If id <> mFirst Then Exit Sub
    If Msg = 581 Then
        If mState = MouseWaits Then
            If Abs(X - mX(0)) <= SLACK And Abs(Y - mY(0)) <= SLACK Then Exit Sub
            Press
        End If
        mX(i) = X: mY(i) = Y
        If mState = MouseDown Then Play 6, 0, X, Y Else TellPinch 0, Spread(), Turning()
    Else
        If mState = MouseWaits Then Press
        If mState = MouseDown Then Play 5, 1, X, Y Else TellPinch 4, Spread(), Turning()
        mState = MouseNone
    End If
End Sub

Private Sub Press()
    mState = MouseDown
    Play 4, 1, mX(0), mY(0)
End Sub

' The mouse goes there and does it: 4 ButtonPress, 5 ButtonRelease, 6 only moves.
Private Sub Play(ByVal Kind As Long, ByVal Button As Long, ByVal X As Long, ByVal Y As Long)
    If mTest = 0 Then Exit Sub
    Fake 6, 0, X, Y
    If Kind <> 6 Then Fake Kind, Button, 0, 0
End Sub

Private Sub Fake(ByVal Kind As Long, ByVal Button As Long, ByVal X As Long, ByVal Y As Long)
    Dim i As Long, k As LongLong
    For i = 1 To 8: mL(i) = 0: Next
    mL(1) = Kind + Button * 256
    If Kind = 6 Then
        mL(3) = mWire.Root
        k = TwoWords(X + OriginX, Y + OriginY)
        mL(6) = MemLong(VarPtr(k))
    End If
    mWire.Request mTest, 2, mL, 9                    ' XTestFakeInput
End Sub

' ---------------------------------------------------------------- two fingers

Private Function Spread() As Long
    Spread = Sqr((mX(1) - mX(0)) ^ 2 + (mY(1) - mY(0)) ^ 2)
End Function

' The line between the two, in degrees with the clock.
Private Function AngleNow() As Double
    Dim dx As Double, dy As Double
    dx = mX(1) - mX(0): dy = mY(1) - mY(0)
    If dx = 0 Then
        AngleNow = 90 * Sgn(dy)
    Else
        AngleNow = Atn(dy / dx) * 57.2957795130823
        If dx < 0 Then AngleNow = AngleNow + 180
    End If
End Function

' How far it turned since the last time.
Private Function Turning() As Double
    Dim a As Double
    a = AngleNow()
    Turning = a - mAngle
    If Turning > 180 Then Turning = Turning - 360
    If Turning <= -180 Then Turning = Turning + 360
    mAngle = a
End Function

Private Sub StartPinch(ByVal hWnd As LongLong)
    Dim w As WinData
    mTurned = 0
    mAngle = AngleNow()
    Set w = WinOf(hWnd)
    If Not w Is Nothing Then SendTo w, 282, 0, 0     ' WM_GESTURENOTIFY
End Sub

' Flags: 1 begins, 4 ends (GF_BEGIN, GF_END). Distance in any unit; Degrees: turned since the last time.
Private Sub TellPinch(ByVal Flags As Long, ByVal Distance As Long, ByVal Degrees As Double)
    mTurned = mTurned + Degrees
    TellOne 3, Flags, Distance
    Dim v As Long
    v = IIf(mTurned > 360, 0, IIf(mTurned < -360, 65535, (360 - mTurned) / 720 * 65535))
    TellOne 5, Flags, v
End Sub

Private Sub TellOne(ByVal What As Long, ByVal Flags As Long, ByVal Value As Long)
    Dim w As WinData, p As LongLong
    Set w = WinOf(mWindow)
    If w Is Nothing Then Exit Sub
    p = VarPtr(mInfo(0))
    MemLong(p) = 56: MemLong(p + 4) = Flags: MemLong(p + 8) = What
    mInfo(2) = mWindow
    mInfo(3) = TwoWords((mX(0) + mX(1)) \ 2, (mY(0) + mY(1)) \ 2)
    mInfo(5) = Value
    SendTo w, 281, What, p                           ' WM_GESTURE
End Sub

' Two fingers on a touchpad: they work where the mouse is.
Private Sub PadEvent(ByVal E As LongLong)
    Dim w As WinData, what As Long
    If Not TakesPinches() Then Exit Sub
    what = MemInteger(E + 8)
    If what = 27 Then
        If mState <> MouseNone Then Exit Sub
        Set w = WindowAt(ScreenX(E), ScreenY(E), WinOf(MemLong(E + 24) And &HFFFFFFFF^))
        If w Is Nothing Then Exit Sub
        If (w.Style And &H8000000) <> 0 Then Exit Sub
        mState = MousePinch: mFirst = 0: mSecond = 0: mWindow = w.Handle
    ElseIf mState <> MousePinch Or mFirst <> 0 Then
        Exit Sub
    End If
    mX(0) = ScreenX(E): mY(0) = ScreenY(E): mX(1) = mX(0): mY(1) = mY(0)
    If what = 29 Then mState = MouseNone
    If what = 27 Then StartPinch mWindow
    TellPinch IIf(what = 27, 1, IIf(what = 29, 4, 0)), MemLong(E + 64) / 65536 * 1000, IIf(what = 27, 0, MemLong(E + 68) / 65536)
End Sub
