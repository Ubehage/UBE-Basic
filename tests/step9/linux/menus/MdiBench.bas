Attribute VB_Name = "MdiBench"
' Compares Windows' MDI (side 0) with MdiClient (side 1): the same steps for both, then what the windows heard and how they stand.
Option Explicit
Private Declare Function CreateDesktopW Lib "user32" (ByVal Name As LongPtr, ByVal Dev As LongPtr, ByVal Mode As LongPtr, ByVal Flags As Long, ByVal Access As Long, ByVal Sec As LongPtr) As LongPtr
Private Declare Function SetThreadDesktop Lib "user32" (ByVal Desk As LongPtr) As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare Function SetForegroundWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Sub SetThemeAppProperties Lib "uxtheme" (ByVal F As Long)
Private Declare Function ImmDisableIME Lib "imm32" (ByVal Id As Long) As Long
Private Declare Function GetTopWindow Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
Private Declare Function GetWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal Cmd As Long) As LongPtr
Private Declare Function GetMenuItemInfoW Lib "user32" (ByVal hMenu As LongPtr, ByVal Item As Long, ByVal ByPos As Long, ByVal P As LongPtr) As Long
Private Declare Function GetMenuItemRect Lib "user32" (ByVal hWnd As LongPtr, ByVal hMenu As LongPtr, ByVal Item As Long, ByVal R As LongPtr) As Long
Private Declare Function IsWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function SetKeyboardState Lib "user32" (ByVal Keys As LongPtr) As Long

Public mSide As Long
Public mFrame As LongLong
Public mClient As LongLong
Public mKids(0 To 40) As LongLong
Public mKidCount As Long
Private mMenus(0 To 9) As LongLong        ' 0 bar one, 1 its list, 2 bar two, 3 its list, 4 empty bar
Private mLog As String
Private mReport As String
Private mTrace As Boolean
Private mQuiet As Boolean
Private mSeen As Long
Private mBad As Long
Private mPics As String
Private mPicNo As Long
Private mCaps As Boolean                ' (option c) Captions.bas makes the frames of our children
Private mLate As Boolean                ' (option l) the procedure of a child is not there yet while it is made, as with UBE's forms
Private mMaking As Boolean
Private mPainted As LongLong           ' the window whose frame Captions draws
Public mNoFocus As Boolean               ' who gets and loses the focus does not count
Private mIdle As Boolean                ' the queue is emptied
Private mNow As Boolean                 ' what happens goes to the file at once

Public Sub Say(ByVal T As String)
    Open mReport For Append As #9
    Print #9, T
    Close #9
End Sub

Private Sub Note(ByVal T As String)
    If mNow Then Say T Else mLog = mLog & T & vbLf
End Sub

' A maximized child hears its size twice from Windows when scroll bars go, and at other times: the last one of a step counts.
Private Function OneSize(ByVal T As String) As String
    Dim a() As String, i As Long, last As String
    a = Split(T, vbLf)
    For i = 0 To UBound(a) - 1
        If InStr(a(i), " 5 2 ") > 0 Then
            last = a(i) & vbLf
        Else
            If Left$(a(i), 7) = "  order" Then OneSize = OneSize & last: last = ""
            OneSize = OneSize & a(i) & vbLf
        End If
    Next
End Function

Public Sub MdiStart(ByVal Report As String, ByVal Themed As Long, ByVal Trace As Boolean)
    Dim d As LongLong
    mReport = Report: mTrace = Trace
    Open Report For Output As #9
    Close #9
    d = CreateDesktopW(StrPtr("UbeMdi" & GetCurrentProcessId()), 0, 0, 0, &H10000000, 0)
    If SetThreadDesktop(d) = 0 Then Say "no desktop": End
    SetThemeAppProperties Themed
    ImmDisableIME 0
    Register "Mdi.Frame", AddressOf FrameProc, 0, 16
    Register "Mdi.Child", AddressOf ChildProc, 0, 6
    Register "Ube.MdiClient", AddressOf MdiClient.MdiProc, 8, 13
End Sub

Public Sub MdiEnd()
    Say mSeen & " compared, " & mBad & " failed"
End Sub

Private Sub Register(ByVal Name As String, ByVal Proc As LongLong, ByVal Extra As Long, ByVal Brush As Long)
    Dim wc(0 To 9) As LongLong, r As Long
    MemLong(VarPtr(wc(0))) = 80
    wc(1) = Proc
    MemLong(VarPtr(wc(2)) + 4) = Extra
    wc(3) = SysInstance()
    wc(5) = Win32.LoadCursorW(0, 32512)
    wc(6) = Brush
    wc(8) = StrPtr(Name)
    r = Win32.RegisterClassExW(VarPtr(wc(0)))
    If r = 0 Then Say "no class " & Name
End Sub

Private Function KidName(ByVal H As LongLong) As String
    Dim i As Long
    If H = 0 Then KidName = "0": Exit Function
    If H = mFrame Then KidName = "frame": Exit Function
    If H = mClient Then KidName = "client": Exit Function
    For i = 1 To mKidCount
        If mKids(i) = H Then KidName = "k" & i: Exit Function
    Next
    KidName = "sth"
End Function

Private Function FrameProc(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Dim r(0 To 3) As Long
    If hWnd = mFrame And Not mQuiet Then
        Select Case Msg
        Case 7, 8: If Not mNoFocus Then Note "   frame " & Msg & " " & KidName(W)
        Case 161, 513, 514: Note "   frame " & Msg
        Case 273, 274: Note "   frame " & Msg & " " & Hex$(W) & " " & KidName(L)
        Case 279: Note "   frame init " & MenuName(W) & " " & Hex$(L)
        Case &H11F: Note "   frame select " & Hex$(W) & " " & MenuName(L)
        End Select
    End If
    If mSide = 0 Then FrameProc = Win32.DefFrameProcW(hWnd, mClient, Msg, W, L): Exit Function
    If Msg = 274 Then If MenuBars.MenuBarKey(hWnd, Msg, W, L) Then Exit Function
    If Msg = 161 And W = 5 Then                                       ' (what the core of Linux does)
        Win32.GetWindowRect hWnd, VarPtr(r(0))
        MenuBars.MenuBarMouse hWnd, 513, CInt2(L And 65535) - r(0) - 8, CInt2((L \ 65536) And 65535) - r(1) - 31
        Exit Function
    End If
    FrameProc = MdiClient.DefFrameProcW(hWnd, mClient, Msg, W, L)
    If Msg = 131 Then MemLong(L + 4) = MemLong(L + 4) + MenuBarHigh(hWnd, MemLong(L + 8) - MemLong(L))
End Function

Private Function MenuName(ByVal H As LongLong) As String
    Dim i As Long
    If H = 0 Then MenuName = "0": Exit Function
    For i = 0 To 4
        If mMenus(i) = H Then MenuName = "m" & i: Exit Function
    Next
    MenuName = "sys"
End Function

Private Function ChildProc(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Dim s As String
    If Msg = 129 Then mKids(mKidCount) = hWnd
    If Not mQuiet Then
        Select Case Msg
        Case 546: s = KidName(W) & " " & KidName(L)
        Case 5: s = W & " " & (L And 65535) & "x" & ((L \ 65536) And 65535)
        Case 3: s = CInt2(L And 65535) & "," & CInt2((L \ 65536) And 65535)
        Case 7, 8: If Not mNoFocus Then s = KidName(W)
        Case 134: If Not mIdle Then s = Hex$(W)                    ' (this desktop activates windows when it likes)
        Case 24, 274: s = Hex$(W)
        Case 16, 2, 1: s = "-"
        Case 279: s = "init " & MenuName(W) & " " & Hex$(L)
        Case &H11F: s = "select " & Hex$(W)
        End Select
        If s <> "" Then Note "   " & KidName(hWnd) & " " & Msg & " " & s
    End If
    If mLate And mMaking Then If hWnd = mKids(mKidCount) Then ChildProc = Win32.DefWindowProcW(hWnd, Msg, W, L): Exit Function
    If mSide = 1 And mCaps Then If CapsProc(hWnd, Msg, W, L, ChildProc) Then Exit Function
    If mSide = 0 Then ChildProc = Win32.DefMDIChildProcW(hWnd, Msg, W, L) Else ChildProc = MdiClient.DefMDIChildProcW(hWnd, Msg, W, L)
End Function

' What the core of Linux does with captions: they come from Captions.bas.
Private Function CapsProc(ByVal hWnd As LongLong, ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong, ByRef Answer As LongPtr) As Boolean
    Dim r(0 To 3) As Long, dc As LongLong, k As LongLong
    Win32.GetWindowRect hWnd, VarPtr(r(0))
    CapsProc = True
    Select Case Msg
    Case 133: Repaint hWnd
    Case 134
        k = MdiClient.DefMDIChildProcW(hWnd, 134, W, -1)
        Repaint hWnd
        Answer = 1
    Case 132: Answer = Captions.CaptionHit(hWnd, CInt2(L And 65535) - r(0), CInt2((L \ 65536) And 65535) - r(1))
    Case 161 To 165: CapsProc = Captions.CaptionMouse(hWnd, Msg, W, L)
    Case 274
        If (W And &HFFF0&) = &HF040& Or (W And &HFFF0&) = &HF050& Then CapsProc = False Else CapsProc = Captions.CaptionCommand(hWnd, W, L)
    Case Else: CapsProc = False
    End Select
End Function

Private Sub Repaint(ByVal hWnd As LongLong)
    Dim dc As LongLong
    dc = Win32.GetWindowDC(hWnd)
    Captions.CaptionPaint hWnd, dc
    Win32.ReleaseDC hWnd, dc
End Sub

Private Function CInt2(ByVal V As LongLong) As Long
    CInt2 = V
    If V > 32767 Then CInt2 = V - 65536
End Function

' ---------------------------------------------------------------- how it stands

Private Function RectIn(ByVal H As LongLong) As String
    Dim r(0 To 3) As Long, p(0 To 1) As Long
    Win32.GetWindowRect H, VarPtr(r(0))
    Win32.ClientToScreen mClient, VarPtr(p(0))
    RectIn = (r(0) - p(0)) & "," & (r(1) - p(1)) & "+" & (r(2) - r(0)) & "x" & (r(3) - r(1))
End Function

Private Function TextOf(ByVal H As LongLong) As String
    Dim s As String, n As Long
    s = Space$(200)
    n = Win32.GetWindowTextW(H, StrPtr(s), 200)
    TextOf = Left$(s, n)
End Function

Private Function MenuText(ByVal M As LongLong) As String
    Dim i As Long, n As Long, d(0 To 9) As LongLong, p As LongLong, s As String
    If M = 0 Then MenuText = "none": Exit Function
    If mSide = 0 Then n = Win32.GetMenuItemCount(M) Else n = MenuBars.GetMenuItemCount(M)
    MenuText = MenuName(M) & ":"
    For i = 0 To n - 1
        s = String$(100, 0)
        p = VarPtr(d(0))
        MemLong(p) = 80: MemLong(p + 4) = &H1C7
        d(7) = StrPtr(s): d(8) = 100: d(9) = 0
        If mSide = 0 Then GetMenuItemInfoW M, i, 1, p Else MenuBars.GetMenuItemInfoW M, i, 1, p
        s = Left$(s, InStr(s & vbNullChar, vbNullChar) - 1)
        MenuText = MenuText & " [" & Hex$(MemLong(p + 8)) & " " & Hex$(MemLong(p + 12)) & " " & IIf(d(3) = 0, Hex$(MemLong(p + 16)), "") & " " & MenuName(d(3)) & " " & Hex$(d(9)) & " " & s & "]"
    Next
End Function

Private Sub Stand()
    Dim s As String, h As LongLong, r(0 To 3) As Long, i As Long, k As Long, si(0 To 6) As Long, style As LongLong, isBig As Long
    h = GetTopWindow(mClient)
    Do Until h = 0
        i = 0
        For k = 1 To mKidCount
            If mKids(k) = h Then i = k
        Next
        If i > 0 Then
            style = Win32.GetWindowLongPtrW(h, -16)
            s = s & " k" & i & "#" & (Win32.GetWindowLongPtrW(h, -12) - 57344) & " " & RectIn(h) & IIf((style And &H20000000) <> 0, " min", "") & IIf((style And &H1000000) <> 0, " max", "") & IIf((style And &H10000000) = 0, " hid", "") & _
                IIf((style And &H8000000) <> 0, " off", "") & IIf((style And &H80000) = 0, " nosys", "")
        Else
            s = s & " other"
        End If
        h = GetWindow(h, 2)
    Loop
    Note "  order" & s
    Win32.GetClientRect mClient, VarPtr(r(0))
    s = "  client " & r(2) & "x" & r(3)
    style = Win32.GetWindowLongPtrW(mClient, -16)
    For k = 0 To 1
        si(0) = 28: si(1) = 31
        If (style And (&H100000 * (k + 1))) <> 0 Then
            Win32.GetScrollInfo mClient, k, VarPtr(si(0))
            s = s & " bar" & k & " " & si(2) & " pos " & si(5)
        End If
    Next
    h = Win32.SendMessageW(mClient, 553, 0, VarPtr(isBig))
    Note s & " active " & KidName(h) & " " & isBig & " focus " & KidName(Win32.GetFocus())
    Note "  title " & TextOf(mFrame)
    If mSide = 0 Then h = Win32.GetMenu(mFrame) Else h = MenuBars.GetMenu(mFrame)
    Note "  menu " & MenuText(h) & " / " & MenuText(mMenus(1))
End Sub

' ---------------------------------------------------------------- steps

Private Function NewMenu(ByVal Pop As Boolean) As LongLong
    If mSide = 0 Then
        If Pop Then NewMenu = Win32.CreatePopupMenu() Else NewMenu = Win32.CreateMenu()
    Else
        If Pop Then NewMenu = MenuBars.CreatePopupMenu() Else NewMenu = MenuBars.CreateMenu()
    End If
End Function

Private Sub PutItem(ByVal M As LongLong, ByVal T As String, ByVal Id As Long, ByVal Under As LongLong)
    Dim d(0 To 9) As LongLong, p As LongLong
    p = VarPtr(d(0))
    MemLong(p) = 80: MemLong(p + 4) = &H147
    MemLong(p + 16) = Id: d(3) = Under: d(7) = StrPtr(T)
    If mSide = 0 Then Win32.InsertMenuItemW M, 1000, 1, p Else MenuBars.InsertMenuItemW M, 1000, 1, p
End Sub

Private Sub MakeMenus()
    Dim i As Long, f As LongLong
    For i = 0 To 2 Step 2
        mMenus(i) = NewMenu(False)
        f = NewMenu(True)
        PutItem f, "&Open", 11 + i, 0
        PutItem f, "E&xit", 12 + i, 0
        PutItem mMenus(i), IIf(i = 0, "&File", "&Second"), 21 + i, f
        mMenus(i + 1) = NewMenu(True)
        PutItem mMenus(i + 1), "&Cascade", 31 + i, 0
        PutItem mMenus(i), "&Window", 41 + i, mMenus(i + 1)
    Next
    mMenus(4) = NewMenu(False)
End Sub

Private Function Kid(ByVal T As String) As LongLong
    If T = "" Then Exit Function
    If Val(T) > 0 And Val(T) <= mKidCount Then If IsWindow(mKids(Val(T))) <> 0 Then Kid = mKids(Val(T))
End Function

Private Sub NewKid(A() As String)
    Dim x As Long, y As Long, w As Long, h As Long, st As LongLong, b() As String, n As Long, r As LongLong, t As String
    x = &H80000000: y = x: w = x: h = x
    If UBound(A) > 2 Then b = Split(A(3), ","): x = Val(b(0)): y = Val(b(1)): w = Val(b(2)): h = Val(b(3))
    st = Val("&H" & A(1) & "&")
    mKidCount = mKidCount + 1: n = mKidCount
    t = A(2)
    mMaking = True
    If mSide = 0 Then
        r = Win32.CreateWindowExW(64, StrPtr("Mdi.Child"), StrPtr(t), st Or &H40000000, x, y, w, h, mClient, 0, SysInstance(), 0)
    Else
        r = MdiClient.MdiCreate(0, StrPtr("Mdi.Child"), StrPtr(t), st Or &H40000000, x, y, w, h, mClient, SysInstance(), 0)
    End If
    mMaking = False
    mKids(n) = r
    Note "  made " & Hex$(Win32.GetWindowLongPtrW(r, -16)) & " id " & Win32.GetWindowLongPtrW(r, -12)
End Sub

Private Sub Accel(ByVal Key As Long, ByVal Keys As String)
    Dim m(0 To 5) As LongLong, k(0 To 255) As Byte, r As Long
    k(17) = 128
    If Keys = "s" Then k(16) = 128
    SetKeyboardState VarPtr(k(0))
    m(0) = mClient: m(1) = 256: m(2) = Key: m(3) = 1
    If mSide = 0 Then r = Win32.TranslateMDISysAccel(mClient, VarPtr(m(0))) Else r = MdiClient.TranslateMDISysAccel(mClient, VarPtr(m(0)))
    k(17) = 0: k(16) = 0
    SetKeyboardState VarPtr(k(0))
    Note "  accel " & r
End Sub

Private Sub PostTo(ByVal M As Long, ByVal W As LongLong, ByVal L As LongLong)
    Dim r As Long
    r = Win32.PostMessageW(mFrame, M, W, L)
End Sub

Private Sub DoStep(ByVal S As String)
    Dim a() As String, b() As String, h As LongLong, r As LongLong, n As Long, q(0 To 3) As Long, w(0 To 3) As Long, k(0 To 255) As Byte
    a = Split(S, ":")
    If UBound(a) > 0 Then h = Kid(a(1))
    Select Case a(0)
    Case "new": NewKid a
    Case "act": r = Win32.SendMessageW(mClient, 546, h, 0)
    Case "next": r = Win32.SendMessageW(mClient, 548, h, 0)
    Case "prev": r = Win32.SendMessageW(mClient, 548, h, 1)
    Case "del": If h <> 0 Then r = Win32.SendMessageW(mClient, 545, h, 0)
    Case "kill": If h <> 0 Then r = Win32.DestroyWindow(h)
    Case "mmax": If h <> 0 Then r = Win32.SendMessageW(mClient, 549, h, 0)
    Case "mres": If h <> 0 Then r = Win32.SendMessageW(mClient, 547, h, 0)
    Case "sw": If h <> 0 Then r = Win32.ShowWindow(h, Val(a(2)))
    Case "sys": If h <> 0 Then r = Win32.SendMessageW(h, 274, Val("&H" & a(2) & "&"), 0)
    Case "fsys": r = Win32.SendMessageW(mFrame, 274, Val("&H" & a(1) & "&"), 0)
    Case "cmd": r = Win32.SendMessageW(mFrame, 273, Val("&H" & a(1) & "&"), 0)
    Case "tile": r = Win32.SendMessageW(mClient, 550, Val(a(1)), 0)
    Case "casc": r = Win32.SendMessageW(mClient, 551, Val(a(1)), 0)
    Case "arr": r = Win32.SendMessageW(mClient, 552, 0, 0)
    Case "pos"
        b = Split(a(2), ",")
        If h <> 0 Then r = Win32.SetWindowPos(h, 0, Val(b(0)), Val(b(1)), Val(b(2)), Val(b(3)), 20)
    Case "top": If h <> 0 Then r = Win32.SetWindowPos(h, 0, 0, 0, 0, 0, 3)
    Case "low": If h <> 0 Then r = Win32.SetWindowPos(h, 1, 0, 0, 0, 0, 19)
    Case "focus": If h <> 0 Then Win32.SetFocus h
    Case "ffocus": Win32.SetFocus mFrame
    Case "text": If h <> 0 Then r = Win32.SetWindowTextW(h, StrPtr(a(2)))
    Case "ftext": r = Win32.SetWindowTextW(mFrame, StrPtr(a(1)))
    Case "on": If h <> 0 Then r = Win32.EnableWindow(h, Val(a(2)))
    Case "size": b = Split(a(1), ","): r = Win32.SetWindowPos(mFrame, 0, 0, 0, Val(b(0)), Val(b(1)), 22)
    Case "csize": b = Split(a(1), ","): r = Win32.SetWindowPos(mClient, 0, 0, 0, Val(b(0)), Val(b(1)), 22)
    Case "key": Accel Val(a(1)), a(2)
    Case "click"
        b = Split(a(1), ",")
        r = Win32.SendMessageW(mClient, 528, 513, Val(b(0)) + Val(b(1)) * 65536)
    Case "mk"                                                         ' mk:letter:key,key : the keyboard opens the menu, then these keys
        PostTo 274, &HF100&, Asc(a(1) & " ") * -(a(1) <> "")
        b = Split(a(2), ",")
        For n = 0 To UBound(b): PostTo 256, Val(b(n)), 1: Next
    Case "ck"                                                         ' the same in a child
        r = Win32.PostMessageW(Kid(a(1)), 274, &HF100&, 45)
        b = Split(a(2), ",")
        For n = 0 To UBound(b): r = Win32.PostMessageW(Kid(a(1)), 256, Val(b(n)), 1): Next
    Case "mb"                                                         ' a click on a title of the bar
        If mSide = 0 Then GetMenuItemRect mFrame, Win32.GetMenu(mFrame), Val(a(1)), VarPtr(q(0)) Else MenuBars.GetMenuItemRect mFrame, MenuBars.GetMenu(mFrame), Val(a(1)), VarPtr(q(0))
        q(0) = (q(0) + q(2)) \ 2: q(1) = (q(1) + q(3)) \ 2
        k(1) = 128: SetKeyboardState VarPtr(k(0))
        PostTo 161, 5, (q(0) And 65535) + (q(1) And 65535) * 65536^
        If mSide = 1 Then Win32.ScreenToClient mFrame, VarPtr(q(0))
        PostTo 514, 0, (q(0) And 65535) + (q(1) And 65535) * 65536^
    Case "menu"
        n = Val(a(1))
        r = Win32.SendMessageW(mClient, 560, mMenus(n), IIf(n < 4, mMenus(IIf(n < 4, n + 1, 0)), 0))
        Note "  was " & MenuName(r): r = 0
        If mSide = 0 Then Win32.DrawMenuBar mFrame Else MenuBars.DrawMenuBar mFrame
    Case "smenu": n = Val(a(1)): r = Win32.SendMessageW(mClient, 560, mMenus(n), IIf(n < 4, mMenus(IIf(n < 4, n + 1, 0)), 0)): r = 0      ' without DrawMenuBar
    Case "draw": If mSide = 0 Then Win32.DrawMenuBar mFrame Else MenuBars.DrawMenuBar mFrame
    Case "refresh": r = Win32.SendMessageW(mClient, 564, 0, 0): r = 0
    Case "scroll": If (Win32.GetWindowLongPtrW(mClient, -16) And IIf(Val(a(1)) = 276, &H100000, &H200000)) <> 0 Then r = Win32.SendMessageW(mClient, Val(a(1)), Val(a(2)), 0)
    Case "nact": r = Win32.SendMessageW(mFrame, 134, Val(a(1)), 0)
    Case "nc"                                                         ' nc:k:message:hit:x,y : a message of the mouse on the frame, at a place of the window
        b = Split(a(4), ",")
        Win32.GetWindowRect h, VarPtr(q(0))
        r = Win32.PostMessageW(h, Val(a(2)), Val(a(3)), ((q(0) + Val(b(0))) And 65535) + ((q(1) + Val(b(1))) And 65535) * 65536^)
        If Val(a(2)) <> 161 Then Exit Sub
        k(1) = 128: SetKeyboardState VarPtr(k(0))
    Case "ms"                                                         ' ms:k:message:x,y : one that comes to the window itself
        b = Split(a(3), ",")
        Win32.GetWindowRect h, VarPtr(q(0))
        q(0) = q(0) + Val(b(0)): q(1) = q(1) + Val(b(1))
        Win32.ScreenToClient h, VarPtr(q(0))
        r = Win32.PostMessageW(h, Val(a(2)), 1, (q(0) And 65535) + (q(1) And 65535) * 65536^)
    Case "ky": r = Win32.PostMessageW(h, 256, Val(a(2)), 1)           ' ky:k:key
    Case "rects"                                                      ' the places of the bar's items, from the frame's left top
        Win32.GetWindowRect mFrame, VarPtr(w(0))
        For n = 0 To 9
            If mSide = 0 Then r = GetMenuItemRect(mFrame, Win32.GetMenu(mFrame), n, VarPtr(q(0))) Else r = MenuBars.GetMenuItemRect(mFrame, MenuBars.GetMenu(mFrame), n, VarPtr(q(0)))
            If r <> 0 Then Note "  item " & n & ": " & q(0) - w(0) & "," & q(1) - w(1) & " " & q(2) - q(0) & "x" & q(3) - q(1)
        Next
        r = 0
    Case "cap"                                                        ' cap:k : a picture of the child, ours by CaptionPaint
        If mSide = 0 Then mPainted = 0 Else mPainted = h
        mPicNo = mPicNo + 1
        s = Picture(h, "out/" & mPics & mSide & "-" & mPicNo & ".bmp")
        mPainted = 0
    Case "fmin": r = Win32.ShowWindow(mFrame, Val(a(1)))
    Case Else: Say "unknown step " & S
    End Select
    Note "  answer " & r
End Sub

Private Sub Pump()
    Dim m(0 To 5) As LongLong
    mIdle = True
    Do While Win32.PeekMessageW(VarPtr(m(0)), 0, 0, 0, 1) <> 0
        Win32.TranslateMessage VarPtr(m(0))
        Win32.DispatchMessageW VarPtr(m(0))
    Loop
    mIdle = False
End Sub

Private Function RunSide(ByVal Side As Long, ByVal How As String, ByVal Steps As String) As String
    Dim a() As String, i As Long, c(0 To 1) As LongLong, st As Long, name As String, n As Long, b() As String
    mPicNo = 0
    mSide = Side: mLog = "": mKidCount = 0: mQuiet = False
    For i = 1 To 40: mKids(i) = 0: Next
    a = Split(How & ",,,,", ",")
    MakeMenus
    mClient = 0
    mFrame = Win32.CreateWindowExW(0, StrPtr("Mdi.Frame"), StrPtr("Frame"), &H2CF0000, 60, 60, Val(a(0)), Val(a(1)), 0, 0, SysInstance(), 0)
    If mSide = 0 Then Win32.SetMenu mFrame, mMenus(0) Else MenuBars.SetMenu mFrame, mMenus(0)
    c(0) = mMenus(1): c(1) = 57344
    st = &H56000000
    mCaps = InStr(a(2), "c") > 0: mLate = InStr(a(2), "l") > 0
    If InStr(a(2), "s") Then st = st Or &H300000
    If InStr(a(2), "a") Then st = st Or 1
    name = IIf(mSide = 0, "MDICLIENT", "Ube.MdiClient")
    mClient = Win32.CreateWindowExW(IIf(InStr(a(2), "e") > 0, 512, 0), StrPtr(name), 0, st, 0, 0, 0, 0, mFrame, 0, SysInstance(), VarPtr(c(0)))
    Win32.ShowWindow mFrame, 5
    SetForegroundWindow mFrame
    Pump
    Stand
    b = Split(Steps, " ")
    For i = 0 To UBound(b)
        If b(i) <> "" Then
            Note " step " & b(i)
            If b(i) Like "nc:*" Or b(i) Like "ms:*" Or b(i) Like "ky:*" Then       ' (these wait for a step that is none of them)
                DoStep b(i)
            ElseIf b(i) = "pic" Then
                n = n + 1
                Win32.UpdateWindow mFrame: Pump
                Picture mFrame, "out/" & mPics & mSide & "-" & n & ".bmp"
            Else
                DoStep Replace(b(i), "_", " ")
                Pump
                Stand
            End If
        End If
    Next
    mQuiet = True
    Win32.DestroyWindow mFrame
    Pump
    RunSide = OneSize(mLog)
End Function

Public Function Picture(ByVal hWnd As LongLong, ByVal File As String) As String
    Dim r(0 To 3) As Long, h(0 To 9) As Long, dc As LongLong, bits As LongLong, bmp As LongLong, w As Long, hi As Long, b() As Byte, n As LongLong, f As Integer
    Win32.GetWindowRect hWnd, VarPtr(r(0))
    w = r(2) - r(0): hi = r(3) - r(1)
    If w <= 0 Or hi <= 0 Then Exit Function
    h(0) = 40: h(1) = w: h(2) = -hi: h(3) = &H200001
    dc = Win32.CreateCompatibleDC(0)
    bmp = Win32.CreateDIBSection(dc, VarPtr(h(0)), 0, VarPtr(bits), 0, 0)
    Win32.SelectObject dc, bmp
    If hWnd = mPainted Then Captions.CaptionPaint hWnd, dc Else Win32.SendMessageW hWnd, 791, dc, 30
    If hWnd = mFrame And mSide = 1 Then                               ' (Windows does not know this bar)
        Win32.SetViewportOrgEx dc, 8, 31, 0
        MenuBars.MenuBarPaint mFrame, dc
        Win32.SetViewportOrgEx dc, 0, 0, 0
    End If
    Win32.GdiFlush
    n = w * 4& * hi
    ReDim b(0 To 53 + n)
    MemInteger(VarPtr(b(0))) = &H4D42: MemLong(VarPtr(b(0)) + 2) = 54 + n: MemLong(VarPtr(b(0)) + 10) = 54
    MemCopy VarPtr(b(0)) + 14, VarPtr(h(0)), 40
    MemCopy VarPtr(b(0)) + 54, bits, n
    f = FreeFile
    Open File For Binary Access Write As #f
    Put #f, , b
    Close #f
    Win32.DeleteDC dc: Win32.DeleteObject bmp
End Function

Public Sub ShowOne(ByVal Side As Long, ByVal Name As String, ByVal How As String, ByVal Steps As String)
    mPics = Name & "-"
    Say "==== " & Name & " : " & How & " : " & Steps
    mNow = True
    How = RunSide(Side, How, Steps)
End Sub

Public Sub Compare(ByVal Name As String, ByVal How As String, ByVal Steps As String)
    Dim a() As String, b() As String, i As Long, k As Long, sa As String, sb As String, at As String
    mPics = Name & "-"
    sa = RunSide(0, How, Steps): sb = RunSide(1, How, Steps)
    mSeen = mSeen + 1
    If sa = sb Then Exit Sub
    mBad = mBad + 1
    If mTrace Then Say Replace(sa, vbLf, vbCrLf) & vbCrLf & "=====" & vbCrLf & Replace(sb, vbLf, vbCrLf)
    Say "FAIL " & Name & " : " & How & " : " & Steps
    a = Split(sa, vbLf): b = Split(sb, vbLf)
    ReDim Preserve a(0 To UBound(a) + UBound(b)): ReDim Preserve b(0 To UBound(a))
    For i = 0 To UBound(a)
        If a(i) <> b(i) Then Exit For
        If Left$(a(i), 5) = " step" Then at = a(i)
    Next
    Say "  after" & at
    For k = i To i + 7
        If k <= UBound(a) Then Say "   W " & a(k)
    Next
    For k = i To i + 7
        If k <= UBound(a) Then Say "   U " & b(k)
    Next
End Sub
