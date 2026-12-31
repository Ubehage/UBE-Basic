Attribute VB_Name = "Drags"
' Drag and drop inside the program (vb6-lang/20-forms.md "VB drag and drop"). While something is dragged the hidden window has the mouse,
' and an outline of the control goes with the pointer. FormData.WindowProc gives the messages to DragMessage.
Option Explicit

Private PerFormThread mSource As Control        ' what is dragged
Private PerFormThread mTarget As Visual         ' what the mouse is over, or Nothing
Private PerFormThread mX As Single              ' the place there that its last event told
Private PerFormThread mY As Single
Private PerFormThread mAt As LongLong           ' the place of the screen that the last event was for
Private PerFormThread mEnd As Long              ' the message that drops it: the button that was held at the start goes up
Private PerFormThread mGrabX As Long            ' where the mouse took it, in pixels from its corner
Private PerFormThread mGrabY As Long
Private PerFormThread mOutline(0 To 3) As LongLong   ' windows: left, top, right, bottom; 0 with a DragIcon
Private PerFormThread mWide As Long
Private PerFormThread mHigh As Long

' A message to the hidden window, or the left button going down somewhere. Not 0: it is dealt with.
Public Function DragMessage(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Dim v As Visual, c As Control
    If hWnd = MainWindow Then
        If mSource Is Nothing Then Exit Function
        If mSource.FormOf() Is Nothing Or Not mSource.IsOn Then DragEnd: Exit Function
        Select Case Msg
        Case 512: Follow
        Case mEnd: DropHere
        Case 533: DragEnd                          ' WM_CAPTURECHANGED: another window took the mouse
        End Select
    ElseIf Msg = 513 Or Msg = 515 Then
        Set v = VisualOf(hWnd)
        If v Is Nothing Then Exit Function
        If hWnd = v.Ground Then Set c = v.BoxUnder(PlaceIn(L, 0), PlaceIn(L, 16))
        If c Is Nothing Then If TypeOf v Is Control Then Set c = v
        ' (what stands on a UserControl drags that)
        Do
            If Not c Is Nothing Then If c.DragsSelf Then Exit Do
            If v.FormOf() Is Nothing Then Exit Function
            Set c = v.FormOf().Host()
            If c Is Nothing Then Exit Function
            Set v = c
        Loop
        DragStart c
        DragMessage = 1
    End If
End Function

' The control goes with the mouse from now on; when the mouse is not on it, it is put there.
Public Sub DragStart(ByVal Source As Control)
    Dim r(0 To 3) As Long, p(0 To 1) As Long, v As Visual
    DragEnd
    If Source.FormOf() Is Nothing Then Exit Sub
    If Win32.IsWindowVisible(Source.FormOf().RealForm.Handle) = 0 Then Exit Sub
    Source.ScreenPlace r
    Win32.GetCursorPos VarPtr(p(0))
    If p(0) < r(0) Or p(1) < r(1) Or p(0) >= r(2) Or p(1) >= r(3) Then
        p(0) = (r(0) + r(2)) \ 2: p(1) = (r(1) + r(3)) \ 2
        Win32.SetCursorPos p(0), p(1)
    End If
    ' whoever has the mouse now hears nothing of the button any more
    Set v = VisualOf(Win32.GetCapture())
    If Not v Is Nothing Then v.PressGone
    mEnd = 514
    If Win32.GetKeyState(1) >= 0 Then
        If Win32.GetKeyState(2) < 0 Then mEnd = 517 Else If Win32.GetKeyState(4) < 0 Then mEnd = 520
    End If
    mAt = MemLongLong(VarPtr(p(0)))
    mGrabX = p(0) - r(0): mGrabY = p(1) - r(1)
    Set mSource = Source
    Set mTarget = Source
    Dragging = True
    Win32.SetCapture MainWindow
    PlaceOn Source, p
    ShowOutline p, r(2) - r(0), r(3) - r(1)
    PointerNow
    Source.RaiseDragOver Source, mX, mY, 0
End Sub

' The mouse moved.
Private Sub Follow()
    Dim p(0 To 1) As Long, v As Visual, s As Control, old As Visual, x As Single, y As Single
    Win32.GetCursorPos VarPtr(p(0))
    Set v = SeenBy(mSource.FormOf(), Beneath(p))
    If v Is mTarget And mAt = MemLongLong(VarPtr(p(0))) Then Exit Sub         ' (Windows also says that it moved when the window under it did)
    mAt = MemLongLong(VarPtr(p(0)))
    If mOutline(0) <> 0 Then MoveOutline p, 17                                ' SWP_NOSIZE, SWP_NOACTIVATE
    Set s = mSource
    If v Is mTarget Then
        If Not v Is Nothing Then PlaceOn v, p: PointerNow: v.RaiseDragOver s, mX, mY, 2
        Exit Sub
    End If
    Set old = mTarget: x = mX: y = mY
    Set mTarget = v
    If Not v Is Nothing Then PlaceOn v, p
    PointerNow
    If Not old Is Nothing Then If Not old.FormOf() Is Nothing Then old.RaiseDragOver s, x, y, 1
    ' (the event may have ended it, or begun another)
    If Not mSource Is s Or v Is Nothing Or Not mTarget Is v Then Exit Sub
    If Not v.FormOf() Is Nothing Then v.RaiseDragOver s, mX, mY, 0
End Sub

' It falls where it is. (All is over before the event, which may show a message box.)
Public Sub DropHere()
    Dim s As Control, v As Visual, x As Single, y As Single
    If mSource Is Nothing Then Exit Sub
    Set s = mSource: Set v = mTarget: x = mX: y = mY
    DragEnd
    If v Is Nothing Then Exit Sub
    If Not v.FormOf() Is Nothing Then v.RaiseDragDrop s, x, y
End Sub

' Nothing is dragged any more, and nobody hears of it.
Public Sub DragEnd()
    Dim i As Long, h As LongLong
    If mSource Is Nothing Then Exit Sub
    Set mSource = Nothing
    Set mTarget = Nothing
    Dragging = False
    For i = 0 To 3
        h = mOutline(i)
        mOutline(i) = 0
        If h <> 0 Then Win32.DestroyWindow h
    Next
    If Win32.GetCapture() = MainWindow Then Win32.ReleaseCapture
End Sub

' The form or control at a place of the screen. A disabled one lets it through to what it stands on; the title of a form is not the form.
Public Function Beneath(P() As Long) As Visual
    Dim v As Visual, h As LongLong, q(0 To 1) As Long, r(0 To 3) As Long, c As Control
    h = Win32.WindowFromPoint(MemLongLong(VarPtr(P(0))))
    Set v = VisualOf(h)
    If v Is Nothing Then Exit Function
    If v.FormOf() Is Nothing Then Exit Function
    q(0) = P(0): q(1) = P(1)
    Win32.ScreenToClient h, VarPtr(q(0))
    If TypeOf v Is Form Then
        Win32.GetClientRect h, VarPtr(r(0))
        If q(0) < 0 Or q(1) < 0 Or q(0) >= r(2) Or q(1) >= r(3) Then Exit Function
    End If
    If h = v.Ground Then Set c = v.BoxUnder(q(0), q(1))
    If c Is Nothing Then Set Beneath = v Else Set Beneath = c
End Function

' What the program's form F has of V: when that is on a UserControl of F, the whole UserControl.
Private Function SeenBy(ByVal F As Form, ByVal V As Visual) As Visual
    Do Until V Is Nothing
        Set SeenBy = V
        If V.FormOf() Is Nothing Or V.FormOf() Is F Then Exit Do
        Set V = V.FormOf().Host()
    Loop
End Function

' The place of the screen as the target tells it.
Private Sub PlaceOn(ByVal Target As Visual, P() As Long)
    Dim q(0 To 1) As Long
    q(0) = P(0): q(1) = P(1)
    Target.FromScreen q
    mX = Target.MouseX(q(0)): mY = Target.MouseY(q(1))
End Sub

' The DragIcon or an arrow; over nothing that belongs to the program, the sign for "not here".
Private Sub PointerNow()
    Dim i As StdPicture
    If mTarget Is Nothing Then Win32.SetCursor Win32.LoadCursorW(0, 32648): Exit Sub
    Set i = mSource.DragPicture
    If Not i Is Nothing Then If Not i.IsEmpty Then Win32.SetCursor i.Handle: Exit Sub
    Win32.SetCursor Win32.LoadCursorW(0, 32512)
End Sub

' A gray frame of the control's size, two pixels wide, that shows what is behind it and that the mouse does not notice.
Private Sub ShowOutline(P() As Long, ByVal W As Long, ByVal H As Long)
    Dim i As StdPicture, k As Long
    Set i = mSource.DragPicture
    If Not i Is Nothing Then If Not i.IsEmpty Then Exit Sub
    mWide = W: mHigh = H
    For k = 0 To 3
        ' WS_EX_LAYERED, WS_EX_NOACTIVATE, WS_EX_TOOLWINDOW, WS_EX_TRANSPARENT, WS_EX_TOPMOST; WS_POPUP, SS_BLACKRECT
        mOutline(k) = Win32.CreateWindowExW(&H80800A8, StrPtr(Win32.StaticClass()), 0, &H80000004, 0, 0, 0, 0, MainWindow, 0, SysInstance(), 0)
        Win32.SetLayeredWindowAttributes mOutline(k), 0, 150, 2
    Next
    MoveOutline P, 80                                                          ' SWP_SHOWWINDOW, SWP_NOACTIVATE
End Sub

' P: where the mouse is.
Private Sub MoveOutline(P() As Long, ByVal Flags As Long)
    Dim x As Long, y As Long, thin As Long, high As Long, inner As Long
    x = P(0) - mGrabX: y = P(1) - mGrabY
    thin = IIf(mWide < 4, mWide \ 2, 2): high = IIf(mHigh < 4, mHigh \ 2, 2): inner = mWide - 2 * thin
    Win32.SetWindowPos mOutline(0), -1, x, y, thin, mHigh, Flags
    Win32.SetWindowPos mOutline(1), -1, x + thin, y, inner, high, Flags
    Win32.SetWindowPos mOutline(2), -1, x + mWide - thin, y, thin, mHigh, Flags
    Win32.SetWindowPos mOutline(3), -1, x + thin, y + mHigh - high, inner, high, Flags
End Sub
