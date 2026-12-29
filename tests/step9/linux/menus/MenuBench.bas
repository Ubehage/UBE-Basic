Attribute VB_Name = "MenuBench"
' Compares menus of Windows (side 0) with those of MenuBars (side 1): the same script of keys and mouse messages for both, then the messages that the
' window got, the places of the items and the pictures of the open menus. Everything on a desktop that nobody sees.
Option Explicit
Private Declare Function CreateDesktopW Lib "user32" (ByVal Name As LongPtr, ByVal Dev As LongPtr, ByVal Mode As LongPtr, ByVal Flags As Long, ByVal Access As Long, ByVal Sec As LongPtr) As LongPtr
Private Declare Function SetThreadDesktop Lib "user32" (ByVal Desk As LongPtr) As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare Function SetForegroundWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function GetMenuItemRect Lib "user32" (ByVal hWnd As LongPtr, ByVal hMenu As LongPtr, ByVal Item As Long, ByVal R As LongPtr) As Long
Private Declare Function FindWindowExW Lib "user32" (ByVal P As LongPtr, ByVal A As LongPtr, ByVal C As LongPtr, ByVal T As LongPtr) As LongPtr
Private Declare Sub SetThemeAppProperties Lib "uxtheme" (ByVal F As Long)

Private Declare Function SetKeyboardState Lib "user32" (ByVal Keys As LongPtr) As Long
Private Declare Function ImmDisableIME Lib "imm32" (ByVal Id As Long) As Long
Private mFrame As LongLong
Private mSide As Long
Private mSteps() As String
Private mAt As Long
Private mWaits As Boolean
Private mX As Long
Private mY As Long
Private mMenus(0 To 19) As LongLong
Private mNames(0 To 19) As String
Private mMenuCount As Long
Private mTopCount As Long
Private mTheme As String
Private mItems(0 To 19) As String
Private mLooks As String
Private mLog As String
Private mKeep As Boolean                  ' all that is seen goes to the file
Private mPics As String                   ' pictures go to files with this start
Private mPicNo As Long
Private mReport As String
Private mSeenPics As String               ' the pictures of side 0
Public mTrace As Boolean
Private mBad As Long
Private mSeen As Long

Public Sub Say(ByVal T As String)
    Open mReport For Append As #9
    Print #9, T
    Close #9
End Sub

Private Sub Note(ByVal T As String)
    mLog = mLog & T & vbLf
End Sub

Public Sub MenuStart(ByVal Report As String, ByVal Themed As Long)
    Dim d As LongLong
    mReport = Report
    Open Report For Output As #9
    Close #9
    d = CreateDesktopW(StrPtr("UbeMenu" & GetCurrentProcessId()), 0, 0, 0, &H10000000, 0)
    If SetThreadDesktop(d) = 0 Then Say "no desktop": End
    SetThemeAppProperties Themed
    ImmDisableIME 0                       ' (it waits for ever now and then on such a desktop)
    Register "Menu.Frame", AddressOf FrameProc
End Sub

Public Sub MenuEnd()
    Say mSeen & " compared, " & mBad & " failed"
End Sub

Private Function MName(ByVal H As LongLong) As String
    Dim i As Long
    If H = 0 Then MName = "0": Exit Function
    For i = 0 To mMenuCount - 1
        If mMenus(i) = H Then MName = mNames(i): Exit Function
    Next
    If H = mFrame Then MName = "frame" Else MName = "?"
End Function

Private Function NumberOf(ByVal H As LongLong) As Long
    For NumberOf = 0 To mMenuCount - 1
        If mMenus(NumberOf) = H Then Exit Function
    Next
    NumberOf = 19: mNames(19) = "?"
End Function

' The menu is on the screen.
Private Function IsOpen(ByVal M As LongLong) As Boolean
    Dim p As LongLong
    IsOpen = (Left$(mNames(NumberOf(M)), 3) = "bar")
    Do
        p = FindWindowExW(0, p, StrPtr(IIf1(mSide = 0)), 0)
        If p = 0 Then Exit Function
        If Win32.IsWindowVisible(p) <> 0 Then If Win32.SendMessageW(p, 481, 0, 0) = M Then IsOpen = True: Exit Function
    Loop
End Function

Private Function IIf1(ByVal Theirs As Boolean) As String
    If Theirs Then IIf1 = "#32768" Else IIf1 = "UBE.Popup"
End Function

' A picture of a window as a hash; also as a file when mPics says so.
Public Function Picture1(ByVal hWnd As LongLong, ByVal File As String) As String
    Dim r(0 To 3) As Long, h(0 To 9) As Long, dc As LongLong, bits As LongLong, bmp As LongLong, w As Long, hi As Long, b() As Byte, n As LongLong, f As Integer
    Dim i As LongLong, sum As LongLong
    Win32.GetWindowRect hWnd, VarPtr(r(0))
    w = r(2) - r(0): hi = r(3) - r(1)
    If w <= 0 Or hi <= 0 Then Exit Function
    h(0) = 40: h(1) = w: h(2) = -hi: h(3) = &H200001
    dc = Win32.CreateCompatibleDC(0)
    bmp = Win32.CreateDIBSection(dc, VarPtr(h(0)), 0, VarPtr(bits), 0, 0)
    Win32.SelectObject dc, bmp
    r(0) = 0: r(1) = 0: r(2) = w: r(3) = hi
    Win32.FillRect dc, VarPtr(r(0)), Win32.GetStockObject(3)
    Win32.SendMessageW hWnd, 791, dc, 30
    Win32.GdiFlush
    n = w * 4& * hi
    For i = 0 To n - 4 Step 4
        ' (of the frame only the bar and the client area: it looks active or not as it likes)
        If hWnd <> mFrame Or (i > w * 120^ And (i \ 4) Mod w > 7 And (i \ 4) Mod w < w - 8 And i < (hi - 8) * 4^ * w) Then sum = (sum * 31 + (MemLong(bits + i) And &HFFFFFF)) And &HFFFFFFFFFFFF^
    Next
    If File <> "" Then
        ReDim b(0 To 53 + n)
        MemInteger(VarPtr(b(0))) = &H4D42: MemLong(VarPtr(b(0)) + 2) = 54 + n: MemLong(VarPtr(b(0)) + 10) = 54
        MemCopy VarPtr(b(0)) + 14, VarPtr(h(0)), 40
        MemCopy VarPtr(b(0)) + 54, bits, n
        f = FreeFile
        Open File For Binary Access Write As #f
        Put #f, , b
        Close #f
    End If
    Win32.DeleteDC dc: Win32.DeleteObject bmp
    Picture1 = Hex$(sum)
End Function

' (Windows underlines the letters or not, as the last thing typed on this PC was a key or the mouse: both are right.)
Private Function EitherPicture(ByVal P As LongLong, ByVal File As String) As String
    Dim s As String
    s = Picture1(P, File)
    If mSide = 0 Then mSeenPics = mSeenPics & s & " "
    If mSide = 1 And InStr(mSeenPics, s) = 0 Then
        MenuLetters = True
        s = Picture1(P, "")
        If InStr(mSeenPics, s) = 0 Then MenuLetters = False: s = Picture1(P, "")
        MenuLetters = False
    End If
    EitherPicture = s
End Function

' What is on the screen: the places of the open menus, of their items, and their pictures.
Private Sub Shots()
    Dim p As LongLong, r(0 To 3) As Long, s As String, kind As String, i As Long, k As Long, f As String, o(0 To 3) As Long
    kind = IIf(mSide = 0, "#32768", "UBE.Popup")
    s = Picture1(mFrame, "")
    If s <> mLooks Then
        mLooks = s
        If mPics <> "" Then mPicNo = mPicNo + 1: s = Picture1(mFrame, mPics & mSide & "-" & Format$(mPicNo, "000") & ".bmp")
        Note "   frame " & s & " " & mPicNo
    End If
    Do
        p = FindWindowExW(0, p, StrPtr(kind), 0)
        If p = 0 Then Exit Do
        If Win32.IsWindowVisible(p) <> 0 Then
            Win32.GetWindowRect p, VarPtr(r(0))
            If mPics <> "" Then mPicNo = mPicNo + 1: f = mPics & mSide & "-" & Format$(mPicNo, "000") & ".bmp"
            i = NumberOf(Win32.SendMessageW(p, 481, 0, 0))      ' MN_GETHMENU
            s = ""
            Win32.GetWindowRect p, VarPtr(o(0))
            For k = 0 To 99
                If ItemRect(mMenus(i), k, r) = 0 Then Exit For
                s = s & " " & r(0) & "," & r(1) & "," & r(2) & "," & r(3)
            Next
            If s <> mItems(i) And (mItems(i) = "" Or o(3) - o(1) < 1000) Then Note "   items " & mNames(i) & ":" & s: mItems(i) = s
            Win32.GetWindowRect p, VarPtr(r(0))
            Note "   popup " & mNames(i) & " " & r(0) & "," & r(1) & "," & r(2) & "," & r(3) & " " & EitherPicture(p, f) & " " & mPicNo
        End If
    Loop
End Sub

Private Function ItemRect(ByVal M As LongLong, ByVal At As Long, r() As Long) As Long
    Dim p As LongLong, o(0 To 3) As Long, f(0 To 3) As Long
    If mSide = 1 Then ItemRect = MenuBars.GetMenuItemRect(mFrame, M, At, VarPtr(r(0))): Exit Function
    ItemRect = GetMenuItemRect(mFrame, M, At, VarPtr(r(0)))
    Do                                                                ' (Windows is lost when the menu was opened by a second item)
        p = FindWindowExW(0, p, StrPtr("#32768"), 0)
        If p = 0 Then Exit Function
        If Win32.IsWindowVisible(p) <> 0 Then If Win32.SendMessageW(p, 481, 0, 0) = M Then Exit Do
    Loop
    Win32.GetWindowRect p, VarPtr(o(0))
    GetMenuItemRect mFrame, M, 0, VarPtr(f(0))
    If f(0) = o(0) + 3 Or o(3) - o(1) > 1000 Then Exit Function
    f(0) = o(0) + 3 - f(0): f(1) = o(1) + 3 - f(1)
    r(0) = r(0) + f(0): r(2) = r(2) + f(0): r(1) = r(1) + f(1): r(3) = r(3) + f(1)
End Function

Private Function FrameProc(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Dim s As String, r(0 To 3) As Long, p(0 To 1) As Long, c(0 To 3) As Long
    Select Case Msg
    Case 275
        If W = 98 Then Note "HANGS": Win32.KillTimer hWnd, 98: Win32.PostMessageW hWnd, 31, 0, 0
        If W = 99 Then Win32.KillTimer hWnd, 99: Note " (waited)": mWaits = False: NextStep: Exit Function
    Case &H121: If Not mWaits Then NextStep
    Case 513 To 521: Note "  mouse " & Msg
    Case &H211, &H212, &H116, &H117, &H11F, &H125, &H120, &H111, &H112, &H215, &H1F, &H7B, &H122, &H126, 256 To 263, &H53, 6, 28, 8, 7
        s = "  " & Hex$(Msg) & " "
        Select Case Msg
        Case &H116, &H117, &H125: s = s & MName(W) & " " & Hex$(L)
        Case &H11F, &H120, &H122: s = s & Hex$(W) & " " & MName(L)
        Case &H215: s = s & MName(L)
        Case 6, 7, 8, 83, &H7B
        Case Else: s = s & Hex$(W) & " " & Hex$(L)
        End Select
        Note s
    End Select
    If mSide = 1 Then
        Select Case Msg
        Case 256 To 262, 274: If MenuBarKey(hWnd, Msg, W, L) Or Msg < 274 Then Exit Function
        Case 31: MenuCancel
        End Select
    End If
    FrameProc = Win32.DefWindowProcW(hWnd, Msg, W, L)
    If mSide = 0 Then Exit Function
    Select Case Msg
    Case 131: MemLong(L + 4) = MemLong(L + 4) + MenuBarHigh(hWnd, MemLong(L + 8) - MemLong(L))
    Case 791
        Win32.GetWindowRect hWnd, VarPtr(r(0))
        Win32.ClientToScreen hWnd, VarPtr(p(0))
        Win32.GetClientRect hWnd, VarPtr(c(0))
        Win32.SetViewportOrgEx W, p(0) - r(0), p(1) - r(1) - MenuBarHigh(hWnd, c(2)), 0
        BarPaint hWnd, W, True
        Win32.SetViewportOrgEx W, 0, 0, 0
    End Select
End Function

Private Sub Post(ByVal M As Long, ByVal W As LongLong, ByVal L As LongLong)
    Dim r As Long
    r = Win32.PostMessageW(mFrame, M, W, L)
End Sub

Private Sub Hold(ByVal Key As Long)
    Dim k(0 To 255) As Byte
    If Key <> 0 Then k(Key) = 128
    SetKeyboardState VarPtr(k(0))
End Sub

Private Sub PostKey(ByVal Vk As Long)
    Post 256, Vk, 1
    Post 257, Vk, &HC0000001^
End Sub

Private Sub NextStep()
    Dim s As String, a() As String, r(0 To 3) As Long, i As Long
    If mAt > 0 Then Shots
    If mAt > UBound(mSteps) + 3 Then Exit Sub
    If mAt > UBound(mSteps) Then s = "cancel" Else s = mSteps(mAt)
    mAt = mAt + 1
    Note " step " & s
    Select Case s
    Case "dn": PostKey 40
    Case "up": PostKey 38
    Case "lf": PostKey 37
    Case "rt": PostKey 39
    Case "esc": PostKey 27
    Case "ent": PostKey 13
    Case "home": PostKey 36
    Case "end": PostKey 35
    Case "pgdn": PostKey 34
    Case "pgup": PostKey 33
    Case "tab": PostKey 9
    Case "del": PostKey 46
    Case "f10": Post 260, 121, 1: Post 261, 121, &HC0000001^
    Case "f1": PostKey 112
    Case "alt": Post 260, 18, &H20000001: Post 257, 18, &HC0000001^
    Case "ld": Hold 1: Post 513, 1, Spot()
    Case "lu": Hold 0: Post 514, 0, Spot()
    Case "ldd": Hold 1: Post 515, 1, Spot()
    Case "md": Post 519, 16, Spot()
    Case "mu": Post 520, 0, Spot()
    Case "rdd": Hold 2: Post 518, 2, Spot()
    Case "rd": Hold 2: Post 516, 2, Spot()
    Case "ru": Hold 0: Post 517, 0, Spot()
    Case "cancel": Post 31, 0, 0
    Case "look": NextStep
    Case Else
        If Left$(s, 1) = "'" Then PostKey Asc(UCase$(Mid$(s, 2))): Exit Sub
        If Left$(s, 2) = "w:" Then mWaits = True: Win32.SetTimer mFrame, 99, Val(Mid$(s, 3)), 0: Exit Sub
        If Left$(s, 3) = "mv:" Then
            If InStr(s, ",") > 0 Then
                a = Split(Mid$(s, 4), ",")
                mX = Val(a(0)): mY = Val(a(1))
            Else
                a = Split(Mid$(s, 4), ".")
                For i = 0 To mMenuCount - 1
                    If mNames(i) = a(0) Then
                        If IsOpen(mMenus(i)) Then If ItemRect(mMenus(i), Val(a(1)), r) <> 0 Then mX = (r(0) + r(2)) \ 2: mY = (r(1) + r(3)) \ 2
                    End If
                Next
            End If
            Post 512, 0, Spot()
            Exit Sub
        End If
        Say "unknown step " & s
    End Select
End Sub

Private Function Spot() As LongLong
    Dim p(0 To 1) As Long
    If mSide = 1 Then
        p(0) = mX: p(1) = mY
        Win32.ScreenToClient mFrame, VarPtr(p(0))
        Spot = (p(0) And 65535) + (p(1) And 65535) * 65536^
        Exit Function
    End If
    Spot = (mX And 65535) + (mY And 65535) * 65536^
End Function

' ---------------------------------------------------------------- making menus: a text for each menu, its items between |, an item is
' text [;flags] : g gray, c checked, r radio, d default, b menu bar break, n menu break, > name of a menu under it, #n its number

Private Function NewMenu(ByVal Bar As Boolean) As LongLong
    If mSide = 0 Then
        If Bar Then NewMenu = Win32.CreateMenu() Else NewMenu = Win32.CreatePopupMenu()
    Else
        If Bar Then NewMenu = MenuBars.CreateMenu() Else NewMenu = MenuBars.CreatePopupMenu()
    End If
End Function

Private Sub PutIn(ByVal M As LongLong, ByVal P As LongLong)
    If mSide = 0 Then Win32.InsertMenuItemW M, 1000, 1, P Else MenuBars.InsertMenuItemW M, 1000, 1, P
End Sub

' "bar=&File>A|&Edit>B ; A=..."  a menu comes after those that are in it
Private Sub Build(ByVal Text As String)
    Dim m() As String, i As Long, k As Long, a() As String, at As Long, t As String, fl As String, d(0 To 9) As LongLong, p As LongLong, id As Long, j As Long, h As LongLong
    m = Split(Text, vbLf)
    mMenuCount = 0
    id = 1
    For i = 0 To UBound(m)
        at = InStr(m(i), "=")
        If at > 0 Then
            mNames(mMenuCount) = Trim$(Left$(m(i), at - 1))
            h = NewMenu(Left$(mNames(mMenuCount), 3) = "bar")
            mMenus(mMenuCount) = h
            a = Split(Mid$(m(i), at + 1), "|")
            For k = 0 To UBound(a)
                t = a(k): fl = ""
                at = InStr(t, "~")
                If at > 0 Then fl = Mid$(t, at + 1): t = Left$(t, at - 1)
                For j = 0 To 9: d(j) = 0: Next
                p = VarPtr(d(0))
                MemLong(p) = 80: MemLong(p + 4) = &H147
                If t = "-" Then MemLong(p + 8) = &H800: t = ""
                If InStr(fl, "b") Then MemLong(p + 8) = MemLong(p + 8) Or &H20
                If InStr(fl, "n") Then MemLong(p + 8) = MemLong(p + 8) Or &H40
                If InStr(fl, "r") Then MemLong(p + 8) = MemLong(p + 8) Or &H200
                If InStr(fl, "g") Then MemLong(p + 12) = 3
                If InStr(fl, "c") Then MemLong(p + 12) = MemLong(p + 12) Or 8
                If InStr(fl, "d") Then MemLong(p + 12) = MemLong(p + 12) Or &H1000
                at = InStr(fl, "p")                                    ' p08 ...: a sign (HBMMENU_POPUP_CLOSE ...)
                If at > 0 Then d(9) = Val(Mid$(fl, at + 1, 2)): MemLong(p + 4) = &H1C7
                at = InStr(fl, ">")
                If at > 0 Then
                    For j = 0 To mMenuCount - 1
                        If mNames(j) = Mid$(fl, at + 1) Then d(3) = mMenus(j)
                    Next
                End If
                MemLong(p + 16) = id: id = id + 1
                t = Replace(t, "^", vbTab)
                d(7) = StrPtr(t)
                PutIn h, p
            Next
            mMenuCount = mMenuCount + 1
        End If
    Next
End Sub

Public Sub Pump()
    Dim m(0 To 5) As LongLong, n As Long
    Do While Win32.PeekMessageW(VarPtr(m(0)), 0, 0, 0, 1) <> 0
        n = n + 1
        If n > 1000 Then Say "ENDLESS " & Hex$(m(0)) & " " & Hex$(MemLong(VarPtr(m(1)))) & " frame " & Hex$(mFrame) & " visible " & Win32.IsWindowVisible(m(0)): Exit Sub
        Win32.TranslateMessage VarPtr(m(0))
        Win32.DispatchMessageW VarPtr(m(0))
    Loop
End Sub

' How: "track x,y,flags name", or "sys" (WM_SYSCOMMAND SC_KEYMENU lParam), or "keys" (the first step goes to the window itself), or "press x,y"
Private Function RunSide(ByVal Side As Long, ByVal Menus As String, ByVal How As String, ByVal Steps As String, ByVal Place As String) As String
    Dim a() As String, i As Long, n As Long, h As LongLong, r(0 To 3) As Long, b() As String
    For i = 0 To 19: mItems(i) = "": Next
    If Side = 0 Then mSeenPics = ""
    mX = 0: mY = 0
    mSide = Side: mLog = "": mLooks = "": mPicNo = 0
    Build Menus
    a = Split(Place, ",")
    mFrame = Win32.CreateWindowExW(0, StrPtr("Menu.Frame"), StrPtr("bench"), &H10C40000 Or IIf(UBound(a) > 3, &H80000, 0), Val(a(0)), Val(a(1)), Val(a(2)), Val(a(3)), 0, 0, SysInstance(), 0)
    If Left$(mNames(mMenuCount - 1), 3) = "bar" Then If mSide = 0 Then Win32.SetMenu mFrame, mMenus(mMenuCount - 1) Else MenuBars.SetMenu mFrame, mMenus(mMenuCount - 1)
    SetForegroundWindow mFrame
    Win32.SetTimer mFrame, 98, 8000, 0
    Pump
    Win32.GetClientRect mFrame, VarPtr(r(0))
    Win32.SendMessageW mFrame, 134, 1, 0
    Note "client " & r(2) & "x" & r(3) & " " & Picture1(mFrame, IIf(mPics = "", "", mPics & mSide & "-frame.bmp"))
    Shots
    mSteps = Split(Steps, " "): mAt = 0: mWaits = False
    b = Split(How, " ")
    Select Case b(0)
    Case "track", "trackl", "trackr", "pre"
        If b(0) = "pre" Then
            For i = 0 To UBound(mSteps): NextStep: Next              ' (all steps are posted before the menu comes)
        End If
        If b(0) = "trackl" Then Hold 1
        If b(0) = "trackr" Then Hold 2
        a = Split(b(1), ",")
        For i = 0 To mMenuCount - 1
            If mNames(i) = b(2) Then h = mMenus(i)
        Next
        If mSide = 0 Then n = Win32.TrackPopupMenu(h, Val(a(2)), Val(a(0)), Val(a(1)), 0, mFrame, 0) Else n = MenuBars.TrackPopupMenu(h, Val(a(2)), Val(a(0)), Val(a(1)), 0, mFrame, 0)
        Note "answer " & n
    Case "sys"
        Note "answer " & Win32.SendMessageW(mFrame, &H112, &HF100&, Val(b(1)))
    Case "press"
        If UBound(b) > 1 Then Win32.SendMessageW mFrame, 274, 61589, 9175164: Win32.SendMessageW mFrame, 274, 61591, 9175164
        a = Split(b(1), ",")
        For i = 0 To mMenuCount - 1
            If mNames(i) = a(0) Then ItemRect mMenus(i), Val(a(1)), r
        Next
        mX = (r(0) + r(2)) \ 2: mY = (r(1) + r(3)) \ 2
        Hold 1
        n = Win32.PostMessageW(mFrame, &HA1, 5, Spot())
    Case "keys": NextStep
    End Select
    Pump
    Hold 0
    Win32.DestroyWindow mFrame
    Pump
    RunSide = mLog
End Function

Public Sub ShowOne(ByVal Name As String, ByVal Menus As String, ByVal How As String, ByVal Steps As String, Optional ByVal Place As String = "100,100,400,300")
    mPics = "out/" & Name & "-"
    Say "==== " & Name & " : " & How & " : " & Steps
    Say Replace(RunSide(0, Menus, How, Steps, Place), vbLf, vbCrLf)
    mPics = ""
End Sub

' Both sides: the first lines that differ, and with Keep all of them.
Public Function Compare(ByVal Name As String, ByVal Menus As String, ByVal How As String, ByVal Steps As String, Optional ByVal Place As String = "100,100,400,300") As Boolean
    Dim a() As String, b() As String, i As Long, sa As String, sb As String, sc As String, pass As Long, at As String
    For pass = 0 To 1
        If pass = 1 Then mPics = "out/" & Name & "-"
        sa = RunSide(0, Menus, How, Steps, Place)
        sb = RunSide(1, Menus, How, Steps, Place)
        mPics = ""
        If sa = sb Then Exit For
    Next
    mSeen = mSeen + 1
    If mSeen Mod 50 = 0 Then Say "(" & mSeen & ")"
    If sa = sb Then Compare = True: Exit Function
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
    For pass = i To i + 9
        If pass <= UBound(a) Then Say "   W " & a(pass)
    Next
    For pass = i To i + 9
        If pass <= UBound(a) Then Say "   U " & b(pass)
    Next
End Function

' Where Windows and MenuBars put the titles of a bar.
Public Sub BarSizes(ByVal Name As String, ByVal Titles As String, ByVal Wide As Long)
    Dim side As Long, k As Long, r(0 To 3) As Long, w(0 To 3) As Long, s(0 To 1) As String
    For side = 0 To 1
        mSide = side
        Build "bar=" & Titles
        mFrame = Win32.CreateWindowExW(0, StrPtr("Menu.Frame"), StrPtr("bench"), &H10C40000, 100, 100, Wide, 200, 0, 0, SysInstance(), 0)
        If side = 0 Then Win32.SetMenu mFrame, mMenus(0) Else MenuBars.SetMenu mFrame, mMenus(0)
        Pump
        Win32.GetWindowRect mFrame, VarPtr(w(0))
        For k = 0 To 20
            If ItemRect(mMenus(0), k, r) = 0 Then Exit For
            s(side) = s(side) & " " & (r(0) - w(0)) & "," & (r(1) - w(1)) & "+" & (r(2) - r(0))
        Next
        Win32.DestroyWindow mFrame
    Next
    If s(0) <> s(1) Then Say Name & vbCrLf & "  W" & s(0) & vbCrLf & "  U" & s(1)
End Sub
