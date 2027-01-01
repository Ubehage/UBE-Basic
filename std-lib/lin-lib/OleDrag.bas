Attribute VB_Name = "OleDrag"
' OLE drag and drop (vb6-lang/20-forms.md "OLE drag and drop"): between the program's own forms and controls and with other programs, which on
' X11 speak "XDND" (version 5, https://freedesktop.org/wiki/Specifications/XDND). What the events are and what a control does by itself is in
' OleCarry.bas; here is the way of the mouse from window to window, and the messages between two programs. The data goes as the clipboard's
' does (XSelection.cls), from the selection XdndSelection. The first member of a program that has to do with it sets FormData.OleProc to
' OleMessage.
'
' Between two UBE programs the effect goes along exactly: in bits of XdndStatus and XdndFinished that others do not use (EXACT and up).
Option Explicit

Private Const EXACT As Long = 256                 ' times the effect; 8 is there for vbDropEffectScroll, 16 always

Private PerFormThread mSel As DragOwner
Private PerFormThread mWnd As LongLong                          ' a window of its own, never seen, that other programs talk to

' what this program drags
Private PerFormThread mOut As Boolean                           ' something is on its way
Private PerFormThread mAllowed As Long
Private PerFormThread mTo As LongLong                           ' the window under the mouse that takes things, or 0
#If GtkControls Then
Private PerFormThread mGtkKeys As Long                          ' the keys and buttons when a form that GTK draws was asked last
#End If
Private PerFormThread mToOwn As Boolean                         ' it is one of this program's
Private PerFormThread mPost As LongLong                         ' the window that hears for it
Private PerFormThread mVersion As Long
Private PerFormThread mEffect As Long                           ' what it would do
Private PerFormThread mWaits As Boolean                         ' it has not answered yet
Private PerFormThread mAskedAt As LongLong
Private PerFormThread mTold As LongLong                         ' the place it was asked about, and what was held then
Private PerFormThread mKeys As Long
Private PerFormThread mIsUbe As Boolean                         ' it is a UBE program: it hears again and again where the mouse is, as in Windows
Private PerFormThread mFinished As Boolean
Private PerFormThread mX As Long
Private PerFormThread mY As Long
Private PerFormThread mMade(0 To 3) As Boolean                  ' the pointers

' what another program drags over this one
Private PerFormThread mFrom As LongLong                         ' its window, or 0
Private PerFormThread mTargets() As LongLong
Private PerFormThread mTargetCount As Long
Private PerFormThread mMay As Long                              ' what it allows; 0: only what each message proposes
Private PerFormThread mTime As LongLong
Private PerFormThread mOver As Boolean                          ' OleCarry knows of it
Private PerFormThread mAtLast As LongLong                       ' the place of the last message, and what it came to
Private PerFormThread mDone As Long
Private PerFormThread mHeld As Long                             ' the mouse buttons of the last message

' ---------------------------------------------------------------- the start

Private Sub Start()
    If Not mSel Is Nothing Then Exit Sub
    XStart
    mWnd = XLib.XCreateWindow(Dpy, RootWnd, -10, -10, 1, 1, 0, 0, 2, 0, 0, 0)                   ' InputOnly
    XLib.XSelectInput Dpy, mWnd, &H400000                                                        ' PropertyChangeMask
    Set mSel = New DragOwner
    mSel.Start Dpy, mWnd, "XdndSelection"
    ClipEvent = AddressOf OnX
End Sub

' FormData.WindowProc and the forms call it. Msg 1: the window of a form is there, and things may be dropped on it from now on;
' 513: the left button goes down. Not 0: the press began to drag something.
Public Function OleMessage(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Dim v(0 To 0) As LongLong
    If Msg = 1 Then
        Start
        v(0) = 5
        PutList hWnd, "XdndAware", v, 1
    ElseIf Msg = 513 Then
        OleMessage = DragPressed(hWnd, W, L)
#If GtkControls Then
    ElseIf Msg = 3 Then
        ' a window of GTK's: X gives its messages to GDK, so it says that mWnd hears for it (XdndProxy)
        Start
        v(0) = 5
        PutList hWnd, "XdndAware", v, 1
        PutList mWnd, "XdndAware", v, 1
        v(0) = mWnd
        XLib.XChangeProperty Dpy, hWnd, mSel.AtomOf("XdndProxy"), 33, 32, 0, VarPtr(v(0)), 1        ' (33: the type WINDOW)
        XLib.XChangeProperty Dpy, mWnd, mSel.AtomOf("XdndProxy"), 33, 32, 0, VarPtr(v(0)), 1
        XLib.XFlush Dpy
#End If
    End If
End Function

' OLEDrag.
Public Sub Drag(ByVal From As Visual)
    DragCarry From, Empty, 0
End Sub

' The source has promised something that is wanted now.
Public Sub AskSource(ByVal Code As Long)
    DragAsks Code
End Sub

Private Sub PutList(ByVal Window As LongLong, ByVal Prop As String, V() As LongLong, ByVal Count As Long)
    XLib.XChangeProperty Dpy, Window, mSel.AtomOf(Prop), 4, 32, 0, VarPtr(V(0)), Count           ' (4: the type ATOM)
End Sub

' A message of XDND to Window, about the window Which.
Private Sub Tell(ByVal Window As LongLong, ByVal Which As LongLong, ByVal Name As String, ByVal L0 As LongLong, ByVal L1 As LongLong, _
    ByVal L2 As LongLong, ByVal L3 As LongLong, ByVal L4 As LongLong)
    Dim e(0 To 23) As LongLong
    e(0) = 33: e(4) = Which: e(5) = mSel.AtomOf(Name): e(6) = 32                                 ' ClientMessage
    e(7) = L0: e(8) = L1: e(9) = L2: e(10) = L3: e(11) = L4
    XLib.XSendEvent Dpy, Window, 0, 0, VarPtr(e(0))
    XLib.XFlush Dpy
End Sub

' Hears whether another program's window is closed, or not any more. (The root window never is, and the core listens to it.)
Private Sub Watch(ByVal Window As LongLong, ByVal Yes As Boolean)
    If Window <> RootWnd Then XLib.XSelectInput Dpy, Window, IIf(Yes, &H20000, 0)                ' StructureNotifyMask
End Sub

' ---------------------------------------------------------------- effects

Private Function ActionOf(ByVal Effect As Long) As LongLong
    If (Effect And 1) <> 0 Then
        ActionOf = mSel.AtomOf("XdndActionCopy")
    ElseIf (Effect And 2) <> 0 Then
        ActionOf = mSel.AtomOf("XdndActionMove")
    ElseIf (Effect And 4) <> 0 Then
        ActionOf = mSel.AtomOf("XdndActionLink")
    End If
End Function

' (an action that only others know is a copy)
Private Function EffectOf(ByVal Action As LongLong) As Long
    Select Case Action
    Case 0
    Case mSel.AtomOf("XdndActionMove"): EffectOf = 2
    Case mSel.AtomOf("XdndActionLink"): EffectOf = 4
    Case Else: EffectOf = 1
    End Select
End Function

' The effect in the bits of an answer: whether it is accepted, and exactly what.
Private Function BitsOf(ByVal Effect As Long) As Long
    BitsOf = (16 Or (Effect And 7)) * EXACT
    If (Effect And 7) <> 0 Then BitsOf = BitsOf Or 1
    If Effect < 0 Then BitsOf = BitsOf Or 8 * EXACT
End Function

Private Function EffectIn(ByVal Bits As LongLong, ByVal Action As LongLong) As Long
    EffectIn = (Bits \ EXACT) And 7
    If EffectIn = 0 And (Bits And 1) <> 0 Then EffectIn = EffectOf(Action): If EffectIn = 0 Then EffectIn = 1
    If (Bits And 8 * EXACT) <> 0 Then EffectIn = EffectIn Or &H80000000
End Function

' ---------------------------------------------------------------- this program drags

' D's data goes with the mouse, until it is dropped or the drag is given up; gives what was done with it.
Public Function CarryData(ByVal D As DataObject, ByVal Allowed As Long) As Long
    Dim msg(0 To 5) As LongLong, goes As Long, what As Long, again As LongLong, p(0 To 1) As Long, quits As Boolean
    Start
    Set mSel.Data = D
    If Not mSel.Own(LastTime) Then mSel.Own 0                    ' (another program may have given it up later than that: 0 is now)
    SayWhat D, Allowed
    mOut = True: mAllowed = Allowed: mTo = 0
#If GtkControls Then
    If GtkCarrying Then CarryData = FromGtk(): Exit Function
#End If
    Win32.SetCapture MainWindow
    Win32.GetCursorPos VarPtr(p(0))
    goes = DragGoesOn(False, Held())
    If goes = 0 Then Point p(0), p(1)
    again = SysMilliseconds() + 50
    Do While goes = 0
        If Win32.PeekMessageW(VarPtr(msg(0)), 0, 0, 0, 1) = 0 Then
            WaitForX 20
        Else
            what = MemLong(VarPtr(msg(1)))
            Select Case what
            Case 512 To 521                                                                      ' the mouse, wherever it is
                p(0) = MemLong(VarPtr(msg(0)) + 36): p(1) = MemLong(VarPtr(msg(0)) + 40)
                If p(0) <> mX Or p(1) <> mY Then Point p(0), p(1): again = SysMilliseconds() + 100
                If what <> 512 Then goes = DragGoesOn(False, Held())
            Case 256, 257, 260, 261                                                              ' keys: Esc, or others than before
                goes = DragGoesOn(msg(2) = 27 And (what = 256 Or what = 260), Held())
                again = 0
            Case 258, 262                                                                        ' (their letters)
            Case 18: quits = True: goes = 1                                                      ' WM_QUIT
            Case Else: MessageTaken 0, VarPtr(msg(0))
            End Select
        End If
        If goes = 0 Then
            If Win32.GetCapture() <> MainWindow Then goes = 1 Else goes = -(DragGoesOn(False, Held()) = 1)
        End If
        ' what is under the mouse hears of it also while that stands still
        If goes = 0 And SysMilliseconds() >= again Then Point mX, mY: again = SysMilliseconds() + 100
    Loop
    If Win32.GetCapture() = MainWindow Then Win32.ReleaseCapture
    If goes = 2 Then CarryData = Drop() Else GoesOff
    mOut = False
    Set mSel.Data = Nothing
    mSel.Disown
    If quits Then Win32.PostMessageW 0, 18, msg(2), 0
End Function

#If GtkControls Then
' The same from a form that GTK draws: GDK has the mouse and hears all of it and of the keys, so X is asked where that is.
Private Function FromGtk() As Long
    Dim msg(0 To 5) As LongLong, goes As Long, again As LongLong, k As Long, p(0 To 1) As Long, quits As Boolean
    mGtkKeys = KeysNow()
    goes = DragGoesOn(False, mGtkKeys)
    Do While goes = 0
        Win32.GetCursorPos VarPtr(p(0))
        k = KeysNow()
        goes = DragGoesOn(GtkEscaped, k)
        If goes <> 0 Then
            If p(0) <> mX Or p(1) <> mY Then Point p(0), p(1)                   ' (still with the button that was down)
            Exit Do
        End If
        If p(0) <> mX Or p(1) <> mY Or k <> mGtkKeys Or SysMilliseconds() >= again Then
            mGtkKeys = k
            Point p(0), p(1)
            again = SysMilliseconds() + 100
        End If
        If Win32.PeekMessageW(VarPtr(msg(0)), 0, 0, 0, 1) = 0 Then
            GtkSys.GuestTurn
            WaitForX 10
        ElseIf MemLong(VarPtr(msg(1))) = 18 Then                                                 ' WM_QUIT
            quits = True: goes = 1
        Else
            MessageTaken 0, VarPtr(msg(0))
        End If
    Loop
    mGtkKeys = k
    If goes = 2 Then FromGtk = Drop() Else GoesOff
    ' (GDK hears that the button went up while it still means nothing)
    GtkSys.GuestTurn
    mOut = False
    Set mSel.Data = Nothing
    mSel.Disown
    If quits Then Win32.PostMessageW 0, 18, msg(2), 0
End Function
#End If

' The keys and buttons that are held: MK_...
Private Function Held() As Long
#If GtkControls Then
    If GtkCarrying Then Held = mGtkKeys: Exit Function
#End If
    If Win32.GetKeyState(1) < 0 Then Held = 1
    If Win32.GetKeyState(2) < 0 Then Held = Held Or 2
    If Win32.GetKeyState(16) < 0 Then Held = Held Or 4
    If Win32.GetKeyState(17) < 0 Then Held = Held Or 8
    If Win32.GetKeyState(4) < 0 Then Held = Held Or 16
    If Win32.GetKeyState(18) < 0 Then Held = Held Or 32
End Function

' The formats and the actions there are, for others to look up.
Private Sub SayWhat(ByVal D As DataObject, ByVal Allowed As Long)
    Dim a(0 To 2) As LongLong, n As Long, i As Long
    mTargetCount = mSel.TargetList(mTargets)
    PutList mWnd, "XdndTypeList", mTargets, mTargetCount
    For i = 0 To 2
        If (Allowed And 2 ^ i) <> 0 Then a(n) = ActionOf(2 ^ i): n = n + 1
    Next
    PutList mWnd, "XdndActionList", a, n
End Sub

' The mouse is at a place of the screen: whatever is there hears of it, and the source of what that would do.
Private Sub Point(ByVal X As Long, ByVal Y As Long)
    Dim w As LongLong, e As Long, news As Boolean
    news = PlaceAt(X, Y) <> mTold Or Held() <> mKeys
    If news Then mWaits = mWaits And SysMilliseconds() < mAskedAt + 1000                         ' (it may have missed one)
    mX = X: mY = Y
    w = AwareAt(X, Y)
    If w <> mTo Then
        GoesOff
        mTo = w
        mToOwn = Not WinOf(w) Is Nothing
#If GtkControls Then
        If Not mToOwn Then mToOwn = Not GtkFormOfWindow(w) Is Nothing
#End If
        If mTo <> 0 Then ComesTo
    End If
    If mTo = 0 Then
        Shows 0
    ElseIf mToOwn Then
        e = mAllowed
        DragHovers PlaceAt(X, Y), Held(), VarPtr(e), False
        mEffect = e
        Shows e
    ElseIf Not mWaits And (news Or mIsUbe) Then
        mWaits = True
        mTold = PlaceAt(X, Y): mKeys = Held()
        mAskedAt = SysMilliseconds()
        Tell mPost, mTo, "XdndPosition", mWnd, 0, TwoOf(X + OriginX, Y + OriginY), LastTime, ActionOf(Wished())
    End If
End Sub

Private Function PlaceAt(ByVal X As Long, ByVal Y As Long) As LongLong
    MemLong(VarPtr(PlaceAt)) = X: MemLong(VarPtr(PlaceAt) + 4) = Y
End Function

Private Function TwoOf(ByVal X As Long, ByVal Y As Long) As LongLong
    TwoOf = (X And 65535) * 65536^ Or (Y And 65535)
End Function

' What the user wants, as the keys say it in Windows: Ctrl copies, Shift moves, both make a link; else it is moved where that is allowed.
Private Function Wished() As Long
    Dim k As Long
    k = Held() And 12
    If k = 12 And (mAllowed And 4) <> 0 Then Wished = 4: Exit Function
    If k <> 8 And (mAllowed And 2) <> 0 Then Wished = 2: Exit Function
    If (mAllowed And 1) <> 0 Then Wished = 1 Else Wished = mAllowed
End Function

' The window at a place of the screen that takes things, looked for from the outside in; 0: there is none.
Private Function AwareAt(ByVal X As Long, ByVal Y As Long) As LongLong
    Dim w As LongLong, child As LongLong, a As Long, b As Long
    w = RootWnd
    Do
        If XLib.XTranslateCoordinates(Dpy, RootWnd, w, X + OriginX, Y + OriginY, a, b, child) = 0 Or child = 0 Then Exit Do
        w = child
        If Takes(w) Then AwareAt = w: Exit Function
    Loop
    If Takes(RootWnd) Then AwareAt = RootWnd                                                     ' (the desktop, for which another window hears)
End Function

' Whether a window takes things; mPost and mVersion become its when it is another program's.
Private Function Takes(ByVal Window As LongLong) As Boolean
    Dim v() As LongLong, p As LongLong
    p = Window
    If mSel.LongsAt(Window, mSel.AtomOf("XdndProxy"), v) > 0 Then
        If v(0) <> 0 Then If mSel.LongsAt(v(0), mSel.AtomOf("XdndProxy"), v) > 0 Then p = v(0)   ' (one that is alive names itself)
    End If
    If mSel.LongsAt(p, mSel.AtomOf("XdndAware"), v) = 0 Then Exit Function
    If v(0) < 3 Then Exit Function
    Takes = True
    If Window = mTo Then Exit Function
    GoesOff
    mPost = p
    mVersion = IIf(v(0) > 5, 5, v(0))
End Function

Private Sub ComesTo()
    Dim t(0 To 2) As LongLong, i As Long
    mEffect = 0: mWaits = False: mIsUbe = False: mKeys = -1
    If mToOwn Then DragEnters 0: Exit Sub
    For i = 0 To 2
        If i < mTargetCount Then t(i) = mTargets(i)
    Next
    Watch mTo, True
    Tell mPost, mTo, "XdndEnter", mWnd, mVersion * 16777216^ Or IIf(mTargetCount > 3, 1, 0), t(0), t(1), t(2)
End Sub

' The mouse is not over mTo any more.
Private Sub GoesOff()
    Dim w As LongLong
    w = mTo
    mTo = 0
    If w = 0 Then Exit Sub
    If mToOwn Then DragLeaves: Exit Sub
    Tell mPost, w, "XdndLeave", mWnd, 0, 0, 0, 0
    Watch w, False
End Sub

' Waits for the answer to the last XdndPosition.
Private Sub Answered(ByVal Milliseconds As Long)
    Dim last As LongLong
    last = SysMilliseconds() + Milliseconds
    Do While mWaits And mTo <> 0 And SysMilliseconds() < last: WaitOn: Loop
End Sub

' It is dropped where the mouse is: what was done with it.
Private Function Drop() As Long
    Dim last As LongLong, e As Long
    If mTo = 0 Then Exit Function
    If mToOwn Then
        e = mAllowed
        If (mEffect And 7) = 0 Then GoesOff: Exit Function
        mTo = 0
        DragDrops 0, PlaceAt(mX, mY), Held(), VarPtr(e)
        Drop = e
        Exit Function
    End If
    Answered 2000
    If Not mWaits And mTo <> 0 And PlaceAt(mX, mY) <> mTold Then Point mX, mY: Answered 2000                   ' (it moved on in the meantime)
    last = SysMilliseconds() + 100                                                               ' (some say no first, and then yes)
    Do While (mEffect And 7) = 0 And Not mIsUbe And mTo <> 0 And SysMilliseconds() < last: WaitOn: Loop
    If mTo = 0 Then Exit Function
    If mWaits Or (mEffect And 7) = 0 Then GoesOff: Exit Function
    mFinished = False
    Tell mPost, mTo, "XdndDrop", mWnd, 0, LastTime, 0, 0
    ' it fetches the data now; one that says nothing more for long is dead
    last = SysMilliseconds() + 10000
    Do Until mFinished Or mTo = 0
        If mSel.GaveAt + 10000 > last Then last = mSel.GaveAt + 10000
        If SysMilliseconds() > last Then mEffect = 0: Exit Do
        WaitOn
    Loop
    If mTo <> 0 Then Watch mTo, False: Drop = mEffect
    mTo = 0
End Function

' The program goes on while the other one works, but the user has to wait.
Private Sub WaitOn()
    Dim msg(0 To 5) As LongLong
    mSel.Tidy
    If Win32.PeekMessageW(VarPtr(msg(0)), 0, 0, 0, 1) = 0 Then WaitForX 20: Exit Sub
    Select Case MemLong(VarPtr(msg(1)))
    Case 256 To 262, 512 To 526
    Case Else: MessageTaken 0, VarPtr(msg(0))
    End Select
End Sub

' ---------------------------------------------------------------- the pointer

' The source's OLEGiveFeedback, and the usual pointer when it has none of its own.
Private Sub Shows(ByVal Effect As Long)
    Dim k As Long
    If DragShowsOwn(Effect) Then Exit Sub
    If (Effect And 1) <> 0 Then
        k = 1
    ElseIf (Effect And 2) <> 0 Then
        k = 2
    ElseIf (Effect And 4) <> 0 Then
        k = 3
    End If
#If GtkControls Then
    If GtkCarrying Then GtkOlePointer k: Exit Sub
#End If
    If Not mMade(k) Then mMade(k) = True: MakePointer k
    Win32.SetCursor 40000 + k
End Sub

' The pointers of a drag, 24 dots wide and high: 0 a circle with a stroke, 1 an arrow and a plus, 2 an arrow and a box, 3 an arrow and an arrow.
Private Sub MakePointer(ByVal Kind As Long)
    Dim face(0 To 95) As Byte, mask(0 To 95) As Byte, x As Long, y As Long, r As Long, c As String, a As LongLong, b As LongLong
    Dim fore(0 To 1) As LongLong, back(0 To 1) As LongLong
    For y = 0 To 23
        For x = 0 To 23
            If Kind = 0 Then
                r = (x - 10) * (x - 10) + (y - 10) * (y - 10)
                c = IIf(r <= 100 And (r >= 36 Or Abs(x - y) <= 2), ".", " ")
                If r <= 81 And (r >= 49 Or Abs(x - y) <= 1) Then c = "X"
            Else
                c = ArrowDot(x, y)
                If x > 10 And y > 11 And x < 22 And y < 23 Then c = SignDot(Kind, x - 11, y - 12)
            End If
            If c <> " " Then mask(y * 4 + x \ 8) = mask(y * 4 + x \ 8) Or 2 ^ (x And 7)
            If c = "X" Then face(y * 4 + x \ 8) = face(y * 4 + x \ 8) Or 2 ^ (x And 7)
        Next
    Next
    MemInteger(VarPtr(back(0)) + 8) = -1: MemInteger(VarPtr(back(0)) + 10) = -1: MemInteger(VarPtr(back(0)) + 12) = -1       ' XColor: white
    a = XLib.XCreateBitmapFromData(Dpy, RootWnd, VarPtr(face(0)), 32, 24)
    b = XLib.XCreateBitmapFromData(Dpy, RootWnd, VarPtr(mask(0)), 32, 24)
    KeepPointer 40000 + Kind, XLib.XCreatePixmapCursor(Dpy, a, b, VarPtr(fore(0)), VarPtr(back(0)), IIf(Kind = 0, 10, 0), IIf(Kind = 0, 10, 0))
    XLib.XFreePixmap Dpy, a: XLib.XFreePixmap Dpy, b
End Sub

Private Function ArrowDot(ByVal X As Long, ByVal Y As Long) As String
    ArrowDot = " "
    If X > 11 Or Y > 16 Then Exit Function
    ArrowDot = Mid$("X           XX          X.X         X..X        X...X       X....X      X.....X     X......X    X.......X   X........X  X.....XXXXX " & _
        "X..X..X     X.X X..X    XX  X..X    X    X..X        X..X         XX    ", Y * 12 + X + 1, 1)
End Function

Private Function SignDot(ByVal Kind As Long, ByVal X As Long, ByVal Y As Long) As String
    Dim ink As Boolean
    ink = X = 0 Or Y = 0 Or X = 10 Or Y = 10
    Select Case Kind
    Case 1: ink = ink Or (X = 5 And Y > 1 And Y < 9) Or (Y = 5 And X > 1 And X < 9)
    Case 2: ink = ink And ((X + Y) And 1) = 0
    Case 3: ink = ink Or (X + Y = 10 And X > 1 And X < 9) Or (Y = 2 And X > 3 And X < 9) Or (X = 8 And Y > 1 And Y < 7)
    End Select
    SignDot = IIf(ink, "X", ".")
End Function

' ---------------------------------------------------------------- what X tells

' XEvents.ClipEvent: P is an event of X that is not one of a window's own.
Public Function OnX(ByVal Unused As LongPtr, ByVal Kind As Long, ByVal P As LongPtr, ByVal Unused2 As LongPtr) As LongPtr
    Dim from As LongLong
    If Kind <> 33 Then
        mSel.OnEvent P
        If Kind = 17 Then                                                                        ' DestroyNotify
            If MemLongLong(P + 40) = mFrom And mFrom <> 0 Then Ends
            If MemLongLong(P + 40) = mTo And mTo <> 0 And Not mToOwn Then mTo = 0
        End If
        Exit Function
    End If
    from = MemLongLong(P + 56)
    Select Case MemLongLong(P + 40)
    Case mSel.AtomOf("XdndStatus")
        If from <> mTo Or mToOwn Or Not mOut Then Exit Function
        mWaits = False
        mEffect = EffectIn(MemLongLong(P + 64), MemLongLong(P + 88))
        mIsUbe = (MemLongLong(P + 64) And 16 * EXACT) <> 0
#If GtkControls Then
        If GtkCarrying Or Win32.GetCapture() = MainWindow Then Shows mEffect
#Else
        If Win32.GetCapture() = MainWindow Then Shows mEffect
#End If
    Case mSel.AtomOf("XdndFinished")
        If from <> mTo Or mToOwn Or Not mOut Then Exit Function
        If mVersion >= 5 Then mEffect = EffectIn(MemLongLong(P + 64), MemLongLong(P + 72))
        mFinished = True
    Case mSel.AtomOf("XdndEnter"): Begins P
    Case mSel.AtomOf("XdndPosition"): If from = mFrom Then Moved P
    Case mSel.AtomOf("XdndLeave"): If from = mFrom Then Ends
    Case mSel.AtomOf("XdndDrop"): If from = mFrom Then Dropped P
    End Select
End Function

' ---------------------------------------------------------------- another program drags over this one

Private Sub Begins(ByVal P As LongLong)
    Dim v() As LongLong, i As Long
    Ends
    If mOut Or MemByte(P + 67) < 3 Then Exit Sub                                                 ' (this program drags itself; an old version)
    mFrom = MemLongLong(P + 56)
    Watch mFrom, True
    mTargetCount = 0
    If (MemLongLong(P + 64) And 1) <> 0 Then mTargetCount = mSel.LongsAt(mFrom, mSel.AtomOf("XdndTypeList"), mTargets)
    If mTargetCount = 0 Then
        ReDim mTargets(0 To 2)
        For i = 0 To 2
            If MemLongLong(P + 72 + i * 8) <> 0 Then mTargets(mTargetCount) = MemLongLong(P + 72 + i * 8): mTargetCount = mTargetCount + 1
        Next
    End If
    mMay = 0
    For i = 0 To mSel.LongsAt(mFrom, mSel.AtomOf("XdndActionList"), v) - 1: mMay = mMay Or EffectOf(v(i)): Next
End Sub

Private Sub Ends()
    If mFrom = 0 Then Exit Sub
    Watch mFrom, False
    mFrom = 0
    If mOver Then mOver = False: DragLeaves
End Sub

Private Sub Moved(ByVal P As LongLong)
    Dim from As LongLong, e As Long, x As Long, y As Long, action As LongLong, k As Long
    from = mFrom
    x = MemLongLong(P + 72) \ 65536 And 65535: y = MemLongLong(P + 72) And 65535
    mTime = MemLongLong(P + 80)
    mAtLast = PlaceAt(x - OriginX, y - OriginY)
    action = MemLongLong(P + 88)
    If Not mOver Then mOver = True: mHeld = 1: DragEnters 1
    e = mMay Or EffectOf(action)
    If e = 0 Then e = 1
    k = KeysNow()
    If (k And 19) = 0 Then k = k Or mHeld Else mHeld = k And 19    ' the last message comes when the button is up already, but the drag still goes on
#If GtkControls Then
    GtkOffered = MemLongLong(P + 32)
#End If
    DragHovers mAtLast, k, VarPtr(e), False
#If GtkControls Then
    GtkOffered = 0
#End If
    mDone = e
    Tell from, from, "XdndStatus", MemLongLong(P + 32), BitsOf(e) Or 2, 0, 0, ChosenOf(e, action)
End Sub

' One action for a program that takes only one: what it proposed, when that is among them.
Private Function ChosenOf(ByVal Effect As Long, ByVal Proposed As LongLong) As LongLong
    If (Effect And EffectOf(Proposed)) <> 0 Then ChosenOf = Proposed Else ChosenOf = ActionOf(Effect)
End Function

Private Sub Dropped(ByVal P As LongLong)
    Dim from As LongLong, e As Long, a As LongLong, n As LongLong
    from = mFrom
    mTime = MemLongLong(P + 72)
    If mOver And (mDone And 7) <> 0 Then
        e = mMay
        If e = 0 Then e = mDone And 7
        mOver = False
#If GtkControls Then
        GtkOffered = MemLongLong(P + 32)
#End If
        DragDrops 1, mAtLast, KeysNow() And Not 19, VarPtr(e)
#If GtkControls Then
        GtkOffered = 0
#End If
        ' a source of another kind takes its data away only when it is asked to
        If (e And 7) = 2 And mFrom <> 0 Then If mSel.Read(mSel.AtomOf("DELETE"), mTime, 1000, a, n) = 1 Then MemFree a
    End If
    mFrom = 0
    Watch from, False
    Tell from, from, "XdndFinished", MemLongLong(P + 32), BitsOf(e), ActionOf(e), 0, 0
End Sub

' The keys and buttons that are held while another program has the mouse: MK_...
Private Function KeysNow() As Long
    Dim r As LongLong, c As LongLong, x As Long, y As Long, a As Long, b As Long, s As Long
    XLib.XQueryPointer Dpy, RootWnd, r, c, x, y, a, b, s
    If (s And 256) <> 0 Then KeysNow = 1
    If (s And 1024) <> 0 Then KeysNow = KeysNow Or 2
    If (s And 1) <> 0 Then KeysNow = KeysNow Or 4
    If (s And 4) <> 0 Then KeysNow = KeysNow Or 8
    If (s And 512) <> 0 Then KeysNow = KeysNow Or 16
    If (s And 8) <> 0 Then KeysNow = KeysNow Or 32
End Function

' ---------------------------------------------------------------- reading what another program has (Data: 1)

Public Function Offers(ByVal Data As LongLong, ByVal Code As Long) As Boolean
    Offers = mSel.BestFor(Code, mTargets, mTargetCount) <> ""
End Function

' Gets it. Error 461 when that fails.
Private Function Obtain(ByVal Code As Long, ByRef P As LongLong, ByRef N As LongLong) As String
    Dim from As LongLong, ok As Boolean
    Obtain = mSel.BestFor(Code, mTargets, mTargetCount)
    from = mFrom
    If Obtain <> "" And from <> 0 Then ok = mSel.Read(mSel.AtomOf(Obtain), mTime, 5000, P, N) = 1
    If mFrom <> 0 Then Watch mFrom, True                                     ' (Read stops listening to its owner)
    If Not ok Then FormError 461
End Function

Public Function Fetch(ByVal Data As LongLong, ByVal Code As Long) As Variant
    Dim p As LongLong, n As LongLong, name As String, number As Long, text As String, b() As Byte
    If Code = 13 Then
        text = FetchText(Data) & vbNullChar
        ReDim b(1 To LenB(text))
        MemCopy VarPtr(b(1)), StrPtr(text), LenB(text)
        Fetch = b
        Exit Function
    End If
    name = Obtain(Code, p, n)
    On Error Resume Next
    If IsPictureFormat(Code) Then Set Fetch = Unpacked(p, n, Code, name) Else Fetch = Unpacked(p, n, Code, name)
    number = Err.Number: text = Err.Description
    On Error GoTo 0
    MemFree p
    If number <> 0 Then Err.Raise number, , text
End Function

Public Function FetchText(ByVal Data As LongLong) As String
    FetchText = Fetch(Data, 1)
End Function

Public Function FetchFiles(ByVal Data As LongLong, Names() As String) As Long
    Dim p As LongLong, n As LongLong
    Obtain 15, p, n
    FetchFiles = UnpackedFiles(p, n, Names)
    MemFree p
End Function
