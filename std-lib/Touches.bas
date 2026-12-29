Attribute VB_Name = "Touches"
' Fingers and pens, and what two fingers do together (vb6-lang/26-system-events.md). Windows' messages come here on both systems; lin-lib makes them of
' what the X server tells (Fingers.bas). What the program does not deal with goes on and becomes the mouse, as in VB6.
Option Explicit

' A finger or pen that is down
Private Type Finger
    Id As Long                    ' Windows' number for it
    Window As LongLong            ' where it went down: all its messages go there
    Target As Visual              ' that window's object, or a control without a window that stands on it
    X As Long                     ' on the screen
    Y As Long
    Force As Single
    IsDone As Boolean             ' the program deals with it: it does not become the mouse
End Type
Private PerThread mFingers() As Finger
Private PerThread mCount As Long
Private PerThread mPinched As Visual       ' two fingers are at work on it
Private PerThread mSpread As LongLong      ' the distance that was told last, and the angle in degrees
Private PerThread mAngle As Double

' WM_POINTERUPDATE 581, WM_POINTERDOWN 582, WM_POINTERUP 583, WM_POINTERCAPTURECHANGED 588 came to V. True: it is dealt with.
Public Function TouchCame(ByVal V As Visual, ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong) As Boolean
    Dim i As Long, id As Long, x As Long, y As Long, force As Single, isPen As Boolean, f As Finger
    id = W And 65535
    x = PlaceIn(L, 0): y = PlaceIn(L, 16)
    If Msg = 588 Or Not Win32.PointerIsTouch(id, isPen, force) Then
        If Msg <> 588 Then Exit Function                 ' (a mouse)
    End If
    If Msg = 582 Then
        Forget id
        f.Id = id: f.Window = V.Handle: f.X = x: f.Y = y: f.Force = force
        Set f.Target = Under(V, x, y)
        f.IsDone = f.Target.RaiseTouch(0, id, x, y, force, isPen)
        ReDim Preserve mFingers(0 To mCount)
        mFingers(mCount) = f
        mCount = mCount + 1
        TouchCame = f.IsDone Or V.Handle = 0
        Exit Function
    End If
    For i = 0 To mCount - 1
        If mFingers(i).Id = id Then Exit For
    Next
    If i = mCount Then Exit Function                     ' (a pen that is only near)
    f = mFingers(i)
    TouchCame = f.IsDone
    If Msg = 581 Then
        If x = f.X And y = f.Y And force = f.Force Then Exit Function
        mFingers(i).X = x: mFingers(i).Y = y: mFingers(i).Force = force
        f.Target.RaiseTouch 1, id, x, y, force, isPen
    Else
        Forget id
        ' (with POINTER_FLAG_CANCELED it did not go up of itself)
        If Msg = 588 Or (W And &H80000000^) <> 0 Then f.Target.RaiseTouch 3, id, x, y, 0, False Else f.Target.RaiseTouch 2, id, x, y, 0, isPen
    End If
    If V.Handle = 0 Then TouchCame = True
End Function

' The finger is up. So are those whose window is gone.
Private Sub Forget(ByVal Id As Long)
    Dim i As Long, none As Finger
    Do While i < mCount
        If mFingers(i).Id = Id Or Win32.IsWindow(mFingers(i).Window) = 0 Then
            mCount = mCount - 1
            mFingers(i) = mFingers(mCount)
            mFingers(mCount) = none
        Else
            i = i + 1
        End If
    Loop
End Sub

' What is at a place of the screen: the control without a window there, or V itself.
Private Function Under(ByVal V As Visual, ByVal X As Long, ByVal Y As Long) As Visual
    Dim p(0 To 1) As Long
    p(0) = X: p(1) = Y
    Win32.ScreenToClient V.Ground, VarPtr(p(0))
    Set Under = V.BoxUnder(p(0), p(1))
    If Under Is Nothing Then Set Under = V
End Function

' WM_GESTURENOTIFY: Windows does not tell of turning unless it is asked to.
Public Sub GestureAsked(ByVal V As Visual)
    Dim c(0 To 5) As Long
    c(0) = 3: c(1) = 1                                   ' GID_ZOOM, GC_ZOOM
    c(3) = 5: c(4) = 1                                   ' GID_ROTATE, GC_ROTATE
    Win32.SetGestureConfig V.Handle, 0, 2, VarPtr(c(0)), 12
End Sub

' WM_GESTURE came to V: for the control without a window under the fingers, or V, then for what that stands on, up to the form. Factor 1 or Degrees 0,
' set by the program, stops it. True: it is dealt with.
Public Function GestureCame(ByVal V As Visual, ByVal L As LongLong) As Boolean
    Dim g(0 To 6) As LongLong, at As LongLong, what As Long, value As LongLong, turn As Double, by As Single, o As Visual, f As Form
    at = VarPtr(g(0))
    MemLong(at) = 56                                     ' GESTUREINFO
    If Win32.GetGestureInfo(L, at) = 0 Then Exit Function
    what = MemLong(at + 8)
    If what <> 3 And what <> 5 Then Exit Function        ' GID_ZOOM, GID_ROTATE
    Win32.CloseGestureInfoHandle L
    GestureCame = True
    value = MemLongLong(at + 40)
    If (MemLong(at + 4) And 1) <> 0 Then Set mPinched = Under(V, MemInteger(at + 24), MemInteger(at + 26))       ' GF_BEGIN
    If what = 3 Then
        value = value And &HFFFFFFFF^
        by = 1
        If (MemLong(at + 4) And 1) = 0 And mSpread <> 0 And value <> 0 Then by = value / mSpread
        mSpread = value
        If by = 1 Then Exit Function
    Else
        ' (0 to 65535 for -2 to 2 pi, against the clock, counted from the beginning)
        If (MemLong(at + 4) And 1) <> 0 Then mAngle = 0: Exit Function
        turn = 360 - (value And 65535) / 65535 * 720
        by = turn - mAngle
        If Abs(by) < 0.02 Then Exit Function
        mAngle = turn
    End If
    Set o = mPinched
    If o Is Nothing Then Set o = V
    Set f = V.FormOf()
    Do Until f Is Nothing
        o.RaisePinch what = 3, by, MemInteger(at + 24), MemInteger(at + 26)
        If f.Handle = 0 Or by = IIf(what = 3, 1, 0) Then Exit Do
        Set o = o.StandsOn()
        If o Is Nothing Then Exit Do
    Loop
    If (MemLong(at + 4) And 4) <> 0 Then Set mPinched = Nothing                ' GF_END
End Function
