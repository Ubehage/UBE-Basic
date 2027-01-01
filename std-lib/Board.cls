VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Board"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What a form and every control that holds others have in common (compiler/DESIGN.md "Forms"): the controls without a window that
' stand on it, the mouse, painting, and the messages that the windows on it send.
Option Explicit

Private mOwner As LongLong        ' the Visual
Private mOther As LongLong        ' what the form sees of a UserControl that others stand on: they stand on this too; else 0
Private mPressed As LongLong      ' the control without a window that the mouse went down on, 0 for the owner itself
Private mHeld As Long             ' the mouse buttons that went down here
Private mClicks As Boolean        ' their going up is a Click
Private mWide As Long             ' its size
Private mTall As Long
Private mGrew As Boolean          ' it has become larger since the last Paint
Private mSwallow As Boolean       ' a click that Validate stopped
Private mOver As LongLong         ' what the mouse is on: the owner, one of those controls, or nothing (0)

Public Sub Start(ByVal Owner As LongLong)
    mOwner = Owner
End Sub

Public Property Let Other(ByVal Address As LongLong)
    mOther = Address
End Property

Private Function List() As Collection
    Dim c As Control, all As Collection
    Set List = VisualAt(mOwner).FormOf().Items
    If mOther = 0 Then Exit Function
    Set all = New Collection
    For Each c In FormObject(ControlAt(mOther).FormAddress).Items
        If c.BoxAddress = mOther Then all.Put c
    Next
    For Each c In List
        If c.BoxAddress = mOwner Then all.Put c
    Next
    Set List = all
End Function

' A control is gone: the mouse button that is held on it means nothing more.
Public Sub Forget(ByVal Address As LongLong)
    If mOver = Address Then mOver = 0
    If mPressed <> Address Or mHeld = 0 Then Exit Sub
    mPressed = 0: mHeld = 0
    VisualAt(mOwner).HoldMouse False
End Sub

' Something is dragged: the button that is held means nothing more.
Public Sub PressGone()
    mPressed = 0: mHeld = 0: mSwallow = False
End Sub

' ---------------------------------------------------------------- the controls without a window

' The topmost one at a place, in pixels.
Public Function BoxAt(ByVal X As Long, ByVal Y As Long) As Control
    Dim c As Control, best As Control
    For Each c In List()
        If c.BoxAddress = mOwner Or c.BoxAddress = mOther Then
            If c.Holds(X, Y) Then
                If c.OwnShown And c.IsOn Then
                    If best Is Nothing Then
                        Set best = c
                    ElseIf c.Layer > best.Layer Then
                        Set best = c
                    End If
                End If
            End If
        End If
    Next
    Set BoxAt = best
End Function

' Draws them, the lowest first. (Of two on the same layer the one that comes first in the .frm is on top.)
Private Sub DrawBoxes(ByVal Dc As LongLong)
    Dim c As Control, i As Long, n As Long, k As Long, all As Collection, order() As LongLong
    Set all = List()
    ReDim order(0 To all.Count)
    For i = all.Count To 1 Step -1
        Set c = all.At(i)
        If (c.BoxAddress = mOwner Or c.BoxAddress = mOther) And c.OwnShown Then
            k = n
            Do While k > 0
                If ControlAt(order(k - 1)).Layer <= c.Layer Then Exit Do
                order(k) = order(k - 1)
                k = k - 1
            Loop
            order(k) = ObjPtr(c)
            n = n + 1
        End If
    Next
    For i = 0 To n - 1
        ControlAt(order(i)).Draw Dc
    Next
End Sub

' Only such a control has to be drawn again: that is no Paint for the program.
Private Function OnBox(R() As Long) As Boolean
    Dim c As Control
    For Each c In List()
        If c.BoxAddress = mOwner Or c.BoxAddress = mOther Then If c.Covers(R) Then OnBox = True: Exit Function
    Next
End Function

' ---------------------------------------------------------------- painting

' WM_SIZE, whose L has the size.
Public Sub Sized(ByVal L As LongLong)
    Dim w As Long, h As Long
    w = L And 65535: h = (L \ 65536) And 65535
    If w > mWide Or h > mTall Then mGrew = True
    mWide = w: mTall = h
End Sub

Public Sub Paint()
    Dim ps(0 To 8) As LongLong, dc As LongLong, r(0 To 3) As Long, i As Long, v As Visual, all As Boolean, late As Boolean     ' PAINTSTRUCT
    Set v = VisualAt(mOwner)
    If v.SeesThrough Then PaintUnder v
    dc = Win32.BeginPaint(v.Handle, VarPtr(ps(0)))
    If Not v.FormOf().IsMaking Then
        For i = 0 To 3
            r(i) = MemLong(VarPtr(ps(0)) + 12 + 4 * i)       ' rcPaint
        Next
        v.PaintFace dc
        If v.Surface.AutoRedraw Then
            v.Surface.Backdrop dc
        ElseIf Not OnBox(r) Then
            If mGrew And v.PaintsAll Then
                ' Paint draws on all of a window that has grown (else only where it was covered), under the controls without one
                Win32.EndPaint v.Handle, VarPtr(ps(0))
                dc = Win32.GetDC(v.Handle)
                all = True
            End If
            mGrew = False
            If ProjectCarried Then If PaintLater(v.Handle) Then late = True
            If Not late Then
                v.Surface.Painting dc
                v.RaisePaint
                v.Surface.Painting 0
            End If
        End If
        If v.Handle = 0 Then Exit Sub
        v.FaceDone dc
        i = Win32.SaveDC(dc)                       ' (it is the program's hDC too)
        DrawBoxes dc
        Win32.RestoreDC dc, i
    End If
    If all Then Win32.ReleaseDC v.Handle, dc Else Win32.EndPaint v.Handle, VarPtr(ps(0))
    If SeeThroughs Then
        If all Then Win32.GetClientRect v.Handle, VarPtr(r(0))
        PaintOver v, r
    End If
End Sub

' All of it, into Dc and not its window, which nobody sees (Carrier.PaintTree).
Public Sub PaintInto(ByVal Dc As LongLong)
    Dim v As Visual, i As Long
    Set v = VisualAt(mOwner)
    If v.FormOf() Is Nothing Then Exit Sub
    v.PaintFace Dc
    If v.Surface.AutoRedraw Or Not v.SeesThrough Then v.Surface.Backdrop Dc
    If Not v.Surface.AutoRedraw Then
        v.Surface.Painting Dc
        v.RaisePaint
        v.Surface.Painting 0
    End If
    If v.Handle = 0 Then Exit Sub
    v.FaceDone Dc
    i = Win32.SaveDC(Dc)
    DrawBoxes Dc
    Win32.RestoreDC Dc, i
End Sub

' What was drawn is gone, and the program gets no Paint for it: Ground also draws the background, the controls without a window
' come on top. With AutoRedraw the memory is shown again.
Public Sub Wipe(ByVal Ground As Boolean)
    Dim v As Visual, dc As LongLong, i As Long, r(0 To 3) As Long
    Set v = VisualAt(mOwner)
    If v.FormOf() Is Nothing Then Exit Sub
    If v.Surface.AutoRedraw Or v.FormOf().IsMaking Or v.SeesThrough Then
        If Ground Then v.Spoil 0, True
        Exit Sub
    End If
    dc = v.OpenContext()
    i = Win32.SaveDC(dc)
    If Ground Then v.Surface.Backdrop dc
    DrawBoxes dc
    Win32.RestoreDC dc, i
    v.CloseContext dc
    If SeeThroughs Then Win32.GetClientRect v.Handle, VarPtr(r(0)): PaintOver v, r
End Sub

' ---------------------------------------------------------------- messages

' True: it is dealt with.
Public Function Message(ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong, ByRef Result As LongPtr) As Boolean
    Dim c As Control, v As Visual, p(0 To 1) As Long
    Select Case Msg
    Case 32                                        ' WM_SETCURSOR
        Set v = VisualAt(mOwner)
        If W = v.Ground And (L And 65535) = 1 Then
            If mHeld <> 0 Then
                Set c = ControlAt(mPressed)
            Else
                Win32.GetCursorPos VarPtr(p(0))
                Win32.ScreenToClient v.Ground, VarPtr(p(0))
                Set c = BoxAt(p(0), p(1))
            End If
            If Not c Is Nothing Then Message = c.SharedMessage(Msg, W, L, Result): Exit Function
        End If
        Message = v.SharedMessage(Msg, W, L, Result)
    Case 43                                        ' WM_DRAWITEM: a DRAWITEMSTRUCT
        Set c = ControlOf(MemLongLong(L + 24))
        If Not c Is Nothing Then c.DrawFace MemLongLong(L + 32), MemLong(L + 16), MemLong(L + 8), L + 40: Result = 1: Message = True
    Case 273                                       ' WM_COMMAND
        If L <> 0 Then
            Set c = ControlOf(L)
            If Not c Is Nothing Then c.Notify (W \ 65536) And 65535
            Message = True
        End If
    Case 276, 277                                  ' WM_HSCROLL, WM_VSCROLL
        If L <> 0 Then
            Set c = ControlOf(L)
            If Not c Is Nothing Then c.Scrolled W And 65535
            Message = True
        End If
    Case 522, 526                                  ' WM_MOUSEWHEEL, WM_MOUSEHWHEEL
        Message = Wheel(Msg, W, L)
    Case 675                                       ' WM_MOUSELEAVE
        Over 0
        If [@Handled]("Visual", "MouseHover") Then HoverGone
    Case 673                                       ' WM_MOUSEHOVER
        If [@Handled]("Visual", "MouseHover") Then Rests HeldButtons(W), PlaceIn(L, 0), PlaceIn(L, 16)
    Case 533                                       ' WM_CAPTURECHANGED
        If [@Handled]("Visual", "MouseCancel") Then If L <> VisualAt(mOwner).Ground Then Taken
    Case 123                                       ' WM_CONTEXTMENU
        If [@Handled]("Visual", "ContextMenu") Then Message = MenuAsked(L)
        If VisualAt(mOwner).Ground <> VisualAt(mOwner).Handle Then Message = True          ' (an MDI form hears of it once)
    Case 523, 524                                  ' WM_XBUTTONDOWN, WM_XBUTTONUP: Windows makes commands of them (back, forward)
        Side Msg, W, PlaceIn(L, 0), PlaceIn(L, 16)
        Message = (VisualAt(mOwner).Handle = 0)
    Case 525                                       ' WM_XBUTTONDBLCLK
        Side 523, W, PlaceIn(L, 0), PlaceIn(L, 16)
        Message = (VisualAt(mOwner).Handle = 0)
    Case 517                                       ' WM_RBUTTONUP: Windows makes WM_CONTEXTMENU of it
        Mouse Msg, W, PlaceIn(L, 0), PlaceIn(L, 16), L
        Message = (VisualAt(mOwner).Handle = 0)
    Case 78                                        ' WM_NOTIFY: Windows draws a button (NM_CUSTOMDRAW)
        If ProjectStyled = 0 Then Exit Function
        If MemLong(L + 16) <> -12 Or Not StylesOn(MemLongLong(L)) Then Exit Function
        Set c = ControlOf(MemLongLong(L))
        If c Is Nothing Then Exit Function
        If MemLong(L + 24) = 1 Then If c.DrawInstead(MemLongLong(L + 32), MemLong(L + 64)) Then Result = 4: Message = True      ' CDDS_PREPAINT, CDRF_SKIPDEFAULT
    Case 307, 308, 312                             ' WM_CTLCOLOREDIT, WM_CTLCOLORLISTBOX, WM_CTLCOLORSTATIC
        Set c = ControlOf(L)
        If Not c Is Nothing Then Result = c.Colors(W): Message = True
    Case 309                                       ' WM_CTLCOLORBTN: what shows round the corners of a button is what it stands on
        If ProjectStyled = 0 Then Exit Function
        If Not StylesOn(L) Then Exit Function
        Set c = ControlOf(L)
        If Not c Is Nothing Then Result = VisualAt(c.BoxAddress).BackBrush(): Message = True
    Case 311                                       ' WM_CTLCOLORSCROLLBAR
        If StylesOn(L) Then Exit Function
        Result = Win32.GetSysColorBrush(20)        ' COLOR_BTNHIGHLIGHT: Windows draws an edge around the track then
        Message = True
    Case 512 To 521
        Mouse Msg, W, PlaceIn(L, 0), PlaceIn(L, 16), L
        Message = True
    End Select
End Function

Private Function ControlOf(ByVal hWnd As LongLong) As Control
    Dim v As Visual
    Set v = VisualOf(hWnd)
    If Not v Is Nothing Then If TypeOf v Is Control Then Set ControlOf = v
End Function

' The wheel: for the control under the mouse, then for the owner. True: the program stopped it.
Private Function Wheel(ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong) As Boolean
    Dim v As Visual, c As Control, x As Long, y As Long, turn As Single
    Set v = VisualAt(mOwner)
    WheelPlace v.Ground, L, x, y
    turn = Turned(W)
    Set c = BoxAt(x, y)
    If Not c Is Nothing Then c.RaiseWheel Msg = 526, HeldButtons(W), x - ToPixels(c.TwipsLeft), y - ToPixels(c.TwipsTop), turn
    If turn <> 0 And v.Handle <> 0 Then v.RaiseWheel Msg = 526, HeldButtons(W), x, y, turn
    Wheel = (turn = 0 Or v.Handle = 0)
End Function

' A side button. (It gives no Click, and no focus.)
Private Sub Side(ByVal Msg As Long, ByVal W As LongLong, ByVal X As Long, ByVal Y As Long)
    Dim c As Control, what As Long
    If mHeld <> 0 Then Set c = ControlAt(mPressed) Else Set c = BoxAt(X, Y)
    what = IIf(Msg = 523, 0, 2)
    If c Is Nothing Then VisualAt(mOwner).RaiseMouse what, SideOf(W), X, Y Else c.MouseAt what, SideOf(W), X, Y
End Sub

' The mouse rests.
Private Sub Rests(ByVal Held As Integer, ByVal X As Long, ByVal Y As Long)
    Dim c As Control
    HoverDone X, Y
    If mHeld <> 0 Then Set c = ControlAt(mPressed) Else Set c = BoxAt(X, Y)
    If c Is Nothing Then VisualAt(mOwner).RaiseHover Held, X, Y Else c.RaiseHover Held, X - ToPixels(c.TwipsLeft), Y - ToPixels(c.TwipsTop)
End Sub

' Something else took the mouse while a button is down: MouseUp does not come.
Private Sub Taken()
    Dim c As Control
    If mHeld = 0 Or Not StillDown(mHeld) Then Exit Sub
    Set c = ControlAt(mPressed)
    mHeld = 0: mPressed = 0
    If mSwallow Then mSwallow = False: Exit Sub
    If c Is Nothing Then VisualAt(mOwner).RaiseCancel Else c.RaiseCancel
End Sub

' A menu is asked for at a place of the screen (-1: by key), of the control without a window there, then of the owner. True: that is all.
Private Function MenuAsked(ByVal L As LongLong) As Boolean
    Dim c As Control, v As Visual, p(0 To 1) As Long, r(0 To 3) As Long
    Set v = VisualAt(mOwner)
    If (L And &HFFFFFFFF^) = &HFFFFFFFF^ Then
        MenuAsked = v.RaiseContext(True, 0, 0)
    Else
        p(0) = PlaceIn(L, 0): p(1) = PlaceIn(L, 16)
        Win32.ScreenToClient v.Ground, VarPtr(p(0))
        Win32.GetClientRect v.Ground, VarPtr(r(0))
        If p(0) < 0 Or p(1) < 0 Or p(0) >= r(2) Or p(1) >= r(3) Then Exit Function         ' (a title and a scroll bar have menus of their own)
        Set c = BoxAt(p(0), p(1))
        If Not c Is Nothing Then MenuAsked = c.RaiseContext(False, p(0) - ToPixels(c.TwipsLeft), p(1) - ToPixels(c.TwipsTop))
        If Not MenuAsked And v.Handle <> 0 Then MenuAsked = v.RaiseContext(False, p(0), p(1))
    End If
    ' (a form is the last to be asked: from an MDI child Windows would go on to the frame)
    If v.Handle = 0 Then
        MenuAsked = True
    ElseIf v.FormOf() Is v Then
        If v.FormOf().Host() Is Nothing Then MenuAsked = True
    End If
End Function

' The mouse is on another one now (0: on none here).
Private Sub Over(ByVal Address As LongLong)
    Dim was As LongLong
    If Address = mOver Then Exit Sub
    was = mOver
    mOver = Address
    If was = 0 Then AskLeave VisualAt(mOwner).Ground Else VisualAt(was).RaiseOver False
    If Address <> 0 And mOver = Address Then VisualAt(Address).RaiseOver True
End Sub

' The mouse on the owner or on one of the controls without a window.
Private Sub Mouse(ByVal Msg As Long, ByVal W As LongLong, ByVal X As Long, ByVal Y As Long, ByVal L As LongLong)
    Dim c As Control, b As Integer, v As Visual, r(0 To 3) As Long, down As Boolean
    b = ButtonOf(Msg)
    down = (Msg = 513 Or Msg = 516 Or Msg = 519)
    Set v = VisualAt(mOwner)
    If Msg = 512 And mHeld <> 0 Then If HeldButtons(W) = 0 Then mHeld = 0: mPressed = 0       ' (it went up where nobody told: over a message box)
    If mHeld <> 0 Then
        Set c = ControlAt(mPressed)
    Else
        Set c = BoxAt(X, Y)
        If c Is Nothing Then Over mOwner Else Over ObjPtr(c)
        If v.Handle = 0 Then Exit Sub
    End If
    If Not c Is Nothing Then
        TipMouse v.Ground, ObjPtr(c), c.TipText, Msg, W, L
    Else
        TipMouse v.Ground, mOwner, v.TipText, Msg, W, L
    End If
    Select Case Msg
    Case 512
        If mSwallow Then Exit Sub
        If [@Handled]("Visual", "MouseHover") Then HoverMove v.Ground, IIf(c Is Nothing, mOwner, ObjPtr(c)), X, Y
        If c Is Nothing Then v.RaiseMouse 1, HeldButtons(W), X, Y Else c.MouseAt 1, HeldButtons(W), X, Y
    Case 514, 517, 520
        If mSwallow Then mSwallow = False: Exit Sub
        If (mHeld And b) = 0 Then Exit Sub
        mHeld = mHeld And Not b
        If mHeld = 0 Then v.HoldMouse False
        If c Is Nothing Then v.RaiseMouse 2, b, X, Y Else c.MouseAt 2, b, X, Y
        If v.Handle = 0 Or Not mClicks Then Exit Sub
        If c Is Nothing Then
            Win32.GetClientRect v.Ground, VarPtr(r(0))
            If X >= 0 And Y >= 0 And X < r(2) And Y < r(3) Then v.RaiseClick
        ElseIf c.Holds(X, Y) Then
            c.RaiseClick
        End If
    Case Else
        If mHeld = 0 Then
            If Not c Is Nothing Then
                If Not c.FormOf().MayLeave(c) Then mSwallow = True: Exit Sub
            ElseIf down Then
                If Not v.TakesPress() Then mSwallow = True: Exit Sub
            End If
            If v.Handle = 0 Then Exit Sub
        End If
        mSwallow = False
        If mHeld = 0 Then mPressed = ObjPtr(c): v.HoldMouse True
        mHeld = mHeld Or b
        mClicks = down
        If mClicks Then
            If c Is Nothing Then v.RaiseMouse 0, b, X, Y Else c.MouseAt 0, b, X, Y
        Else
            If c Is Nothing Then v.RaiseDblClick Else c.RaiseDblClick
        End If
    End Select
End Sub
