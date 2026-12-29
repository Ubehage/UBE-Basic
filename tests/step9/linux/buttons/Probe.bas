Attribute VB_Name = "Probe"
' A sheet to draw on, shown as letters.
Option Explicit
Private Declare Function GetTickCount64 Lib "kernel32" () As LongLong
Public ProbeDc As LongLong
Private mBits As LongLong
Private Const SIDE As Long = 400

Public Sub ProbeStart()
    Dim h(0 To 9) As Long
    h(0) = 40: h(1) = SIDE: h(2) = -SIDE: h(3) = &H200001
    ProbeDc = Win32.CreateCompatibleDC(0)
    Win32.SelectObject ProbeDc, Win32.CreateDIBSection(ProbeDc, VarPtr(h(0)), 0, VarPtr(mBits), 0, 0)
    ProbeClear
End Sub

Public Sub ProbeClear()
    Dim x As Long
    For x = 0 To SIDE * SIDE - 1: MemLong(mBits + x * 4) = &HFF00FF: Next
End Sub

Public Function ProbeAt(ByVal X As Long, ByVal Y As Long) As Long
    ProbeAt = MemLong(mBits + (Y * SIDE + X) * 4) And &HFFFFFF
End Function

Public Sub ProbeShow(ByVal Title As String, ByVal W As Long, ByVal H As Long)
    Dim y As Long
    Win32.GdiFlush
    Console.WriteLine Title
    For y = 0 To H - 1: Console.WriteLine ProbeRow(y, W): Next
End Sub

Public Function ProbeRow(ByVal Y As Long, ByVal W As Long) As String
    Dim x As Long, l As String, c As Long
    For x = 0 To W - 1
        c = ProbeAt(x, Y)
        Select Case c
        Case &HFF00FF: l = l & "."
        Case &HF0F0F0: l = l & "f"
        Case &HFFFFFF: l = l & "W"
        Case &HA0A0A0: l = l & "s"
        Case &H696969: l = l & "d"
        Case &HE3E3E3: l = l & "l"
        Case &H0: l = l & "#"
        Case &H6D6D6D: l = l & "g"
        Case &H646464: l = l & "w"
        Case &HC8C8C8: l = l & "b"
        Case &HF0F0F: l = l & "x"
        Case Else: l = l & "{" & Hex$(c) & "}"
        End Select
    Next
    ProbeRow = l
End Function

' One of the bench's two controls (0 Windows', 1 ours) as letters.
Public Sub ProbeBox(ByVal Title As String, ByVal K As Long)
    Dim r(0 To 3) As Long
    ProbeClear
    Win32.GetWindowRect BenchBox(K), VarPtr(r(0))
    If BenchFocused Then Win32.SetFocus BenchBox(K)
    Win32.SendMessageW BenchBox(K), 791, ProbeDc, 30
    ProbeShow Title, r(2) - r(0), r(3) - r(1)
End Sub

Public Sub ProbeFocus(ByVal K As Long)
    If K < 0 Then Win32.SetFocus BenchTop Else Win32.SetFocus BenchBox(K)
End Sub

' The smallest rectangle around the pixels of a color.
Public Function ProbeBounds(ByVal K As Long, ByVal Color As Long) As String
    Dim r(0 To 3) As Long, x As Long, y As Long, a As Long, b As Long, c As Long, d As Long
    ProbeClear
    Win32.GetWindowRect BenchBox(K), VarPtr(r(0))
    If BenchFocused Then Win32.SetFocus BenchBox(K)
    Win32.SendMessageW BenchBox(K), 791, ProbeDc, 30
    Win32.GdiFlush
    a = 999: b = 999: c = -1: d = -1
    For y = 0 To r(3) - r(1) - 1: For x = 0 To r(2) - r(0) - 1
        If ProbeAt(x, y) = Color Then
            If x < a Then a = x
            If y < b Then b = y
            If x > c Then c = x
            If y > d Then d = y
        End If
    Next: Next
    ProbeBounds = a & "," & b & "-" & c & "," & d
End Function

Public Function ProbeFont(ByVal Name As String, ByVal Size As Long) As LongLong
    ProbeFont = Win32.CreateFontW(-Size, 0, 0, 0, 400, 0, 0, 0, 0, 0, 0, 0, 0, StrPtr(Name))
End Function

' Extent of "Ab", height, average width.
Public Function ProbeMetrics(ByVal Font As LongLong, ByVal Text As String) As String
    Dim t(0 To 20) As Long, s(0 To 1) As Long
    Win32.SelectObject ProbeDc, Font
    Win32.GetTextMetricsW ProbeDc, VarPtr(t(0))
    Win32.GetTextExtentPoint32W ProbeDc, StrPtr(Text), Len(Text), VarPtr(s(0))
    ProbeMetrics = "h" & t(0) & " ave" & t(5) & " max" & t(6) & " w" & s(0)
End Function

Public Sub ProbeFlush()
    Win32.GdiFlush
End Sub

Public Function ProbeSend(ByVal K As Long, ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong) As LongLong
    ProbeSend = Win32.SendMessageW(BenchBox(K), Msg, W, L)
End Function

Private Declare Function GetClassLongPtrW Lib "user32" (ByVal hWnd As LongPtr, ByVal I As Long) As LongPtr
Public Function ProbeClass(ByVal K As Long) As LongLong
    ProbeClass = GetClassLongPtrW(BenchBox(K), -26)
End Function

Public Sub ProbeRegister()
    Register "UBE.Button", AddressOf ButtonProc
    Register "UBE.Scroll", AddressOf ScrollProc
    Register "UBE.Plain", AddressOf ProbePlainProc
    Register "UBE.Frame", AddressOf ProbeFrameProc
    Register "UBE.Tip", AddressOf TipProc
End Sub


Public Function ProbeStyle(ByVal K As Long) As String
    ProbeStyle = Hex$(Win32.GetWindowLongPtrW(BenchBox(K), -16))
End Function

Public Function ProbeCalc(ByVal Text As String, ByVal Wide As Long, ByVal Flags As Long) As String
    Dim p(0 To 3) As Long
    Win32.SelectObject ProbeDc, BenchFont
    p(2) = Wide
    Win32.DrawTextW ProbeDc, StrPtr(Text), Len(Text), VarPtr(p(0)), Flags Or 1024
    ProbeCalc = p(2) & "x" & p(3)
End Function

' ---------------------------------------------------------------- the same random steps on each control, written down and compared

Private mSeed As LongLong

Public Sub DiceSeed(ByVal S As Long)
    mSeed = S * 7919^ + 17
    S = Dice(9) + Dice(9) + Dice(9)
End Sub

' 0 to N - 1.
Public Function Dice(ByVal N As Long) As Long
    mSeed = (mSeed * 1103515245^ + 12345) And &H7FFFFFFF^
    Dice = (mSeed \ 65536) Mod N
End Function

' A number for the picture of a control.
Public Function ProbeSum(ByVal K As Long) As String
    Dim r(0 To 3) As Long, x As Long, y As Long, h As LongLong, w As Long
    Win32.GetWindowRect BenchBox(K), VarPtr(r(0))
    w = r(2) - r(0)
    For y = 0 To r(3) - r(1) - 1: For x = 0 To w - 1: MemLong(mBits + (y * SIDE + x) * 4) = &HF0F0F0: Next: Next
    Win32.SendMessageW BenchBox(K), 791, ProbeDc, 30
    Win32.GdiFlush
    For y = 0 To r(3) - r(1) - 1: For x = 0 To w - 1
        h = (h * 31 + (MemLong(mBits + (y * SIDE + x) * 4) And &HFFFFFF)) And &HFFFFFFFFFF^
    Next: Next
    ProbeSum = Hex$(h)
End Function

' A number for what the control shows on the (hidden) screen.
Public Function ProbeSeen(ByVal K As Long) As String
    Dim r(0 To 3) As Long, x As Long, y As Long, h As LongLong, dc As LongLong
    Win32.GetWindowRect BenchBox(K), VarPtr(r(0))
    dc = Win32.GetWindowDC(BenchBox(K))
    Win32.BitBlt ProbeDc, 0, 0, r(2) - r(0), r(3) - r(1), dc, 0, 0, &HCC0020
    Win32.ReleaseDC BenchBox(K), dc
    Win32.GdiFlush
    For y = 0 To r(3) - r(1) - 1: For x = 0 To r(2) - r(0) - 1
        h = (h * 31 + (MemLong(mBits + (y * SIDE + x) * 4) And &HFFFFFF)) And &HFFFFFFFFFF^
    Next: Next
    ProbeSeen = Hex$(h)
End Function

Public Sub ProbeDo(ByVal K As Long, ByVal What As Long, ByVal N As Long)
    Select Case What
    Case 0: Win32.SetFocus BenchBox(K)
    Case 1: Win32.SetFocus BenchTop
    Case 2: Win32.EnableWindow BenchBox(K), N
    Case 3: Win32.ReleaseCapture
    Case 4: Win32.SetCapture BenchTop
    Case 5: Win32.ShowWindow BenchBox(K), N
    Case 6: Win32.SetWindowPos BenchBox(K), 0, 0, 0, 20 + N, 10 + N \ 3, 22
    Case 7: Win32.SetFocus BenchTop: Win32.ReleaseCapture
    End Select
End Sub

Public Function ProbeWho(ByVal K As Long) As String
    ProbeWho = IIf(Win32.GetFocus() = BenchBox(K), "F", "-") & IIf(Win32.GetCapture() = BenchBox(K), "C", "-")
End Function

' Steps written down by both; says the first that differs.
Public Sub ProbeSame(ByVal What As String, A() As String, B() As String, ByVal N As Long)
    Dim i As Long, j As Long, s As String
    For i = 0 To N - 1
        If A(i) <> B(i) Then
            For j = IIf(i > 5, i - 5, 0) To i - 1: s = s & " / " & A(j): Next
            BenchCheck What & " step " & i & " after" & s, A(i), B(i)
            Exit Sub
        End If
    Next
    For i = 0 To N - 1: BenchCheck "", "", "": Next
End Sub

Public Sub ProbeAll(A() As String, B() As String, ByVal N As Long)
    Dim i As Long
    For i = 0 To N - 1: Console.WriteLine i & " " & A(i) & IIf(A(i) = B(i), "", " <> " & B(i)): Next
End Sub

' Six buttons of any kind in each parent, one clicked after the other: the checks and tab stops of all.
Public Function ProbeGroup(ByVal K As Long, ByVal Seed As Long) As String
    Dim b(0 To 5) As LongLong, i As Long, j As Long, s As String, kind As String, style As Long
    DiceSeed Seed
    kind = IIf(K = 0, "BUTTON", "UBE.Button")
    BenchLog(K) = ""
    For i = 0 To 5
        style = Choose(Dice(5) + 1, 9, 9, 9, 4, Choose(Dice(5) + 1, 0, 3, 7, 6, 2)) Or (Dice(3) = 0) * -&H20000 Or (Dice(5) = 0) * -&H10000 Or &H50000000
        b(i) = Win32.CreateWindowExW(0, StrPtr(kind), 0, style, 100, i * 20, 80, 18, BenchHost(K), 100 + i, SysInstance(), 0)
    Next
    For j = 0 To 7
        i = Dice(6)
        If Dice(6) = 0 Then Win32.EnableWindow b(i), Dice(2)
        If Dice(6) = 0 Then Win32.ShowWindow b(i), Dice(2) * 5
        If Win32.GetWindowLongPtrW(b(i), -16) And &H10000000 Then Win32.SendMessageW b(i), 245, 0, 0     ' (Windows' own never ends when it is hidden)
        s = s & "/" & i & ":"
        For i = 0 To 5: s = s & Win32.SendMessageW(b(i), 242, 0, 0) & IIf(Win32.GetWindowLongPtrW(b(i), -16) And &H10000, "t", "") & " ": Next
    Next
    For i = 0 To 5: Win32.DestroyWindow b(i): Next
    ProbeGroup = s & BenchLog(K)
End Function

' ---------------------------------------------------------------- a script of the mouse, played while messages are handled

Private mScript() As String
Private mNext As Long
Private mWait As Long
Private mWho As Long
Private mTime As LongLong

' Steps: "msg:w:x:y" is posted to the control, "!msg:w:l" sent, "~n" waits n ms, "log:text" writes into the log, "at:msg" the same with y in client numbers.
Public Sub ProbePlay(ByVal K As Long, ByVal Steps As String)
    Dim m(0 To 5) As LongLong
    mScript = Split(Steps, " ")
    mNext = 0: mWait = 0: mWho = K
    mTime = GetTickCount64()
    Win32.SetTimer BenchTop, 4711, 10, AddressOf PlayTick
    Do While mNext <= UBound(mScript) Or Win32.PeekMessageW(VarPtr(m(0)), 0, 0, 0, 0) <> 0
        If Win32.PeekMessageW(VarPtr(m(0)), 0, 0, 0, 1) Then Win32.DispatchMessageW VarPtr(m(0)) Else Win32.WaitMessage
    Loop
    Win32.KillTimer BenchTop, 4711
End Sub

Public ProbeInFrame As Boolean     ' the places of a script are counted from the window's corner

Private Sub PlayTick(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal Id As LongPtr, ByVal T As Long)
    Dim s As String, p() As String
    Do While mNext <= UBound(mScript)
        If GetTickCount64() < mTime Then Exit Sub
        s = mScript(mNext): mNext = mNext + 1
        If Left$(s, 1) = "~" Then
            mTime = GetTickCount64() + Val(Mid$(s, 2))
        ElseIf Left$(s, 1) = "!" Then
            p = Split(Mid$(s, 2), ":")
            BenchLog(mWho) = BenchLog(mWho) & " =" & Win32.SendMessageW(BenchBox(mWho), Val(p(0)), Val(p(1)), Val(p(2)))
        ElseIf s = "$" Then
            ProbeScreen "pic " & mNext, mWho
        ElseIf Left$(s, 1) = "?" Then
            If ProbeInFrame And Win32.GetCapture() <> BenchBox(mWho) Then Win32.SetWindowPos BenchBox(mWho), 0, 0, 0, 0, 0, &H37
            If Win32.GetCapture() <> BenchBox(mWho) Then Win32.InvalidateRect BenchBox(mWho), 0, 1: Win32.UpdateWindow BenchBox(mWho)
            BenchLog(mWho) = BenchLog(mWho) & " " & s & ProbeWho(mWho) & IIf(BenchSnap, "#" & ProbeSeen(mWho), "")
        ElseIf s = "log" Then
            BenchLog(mWho) = BenchLog(mWho) & " " & mNext
        ElseIf s <> "" Then
            p = Split(s, ":")
            If ProbeInFrame Then FramePlace p
            Win32.PostMessageW BenchBox(mWho), Val(p(0)), Val(p(1)), (Val(p(2)) And 65535) Or (Val(p(3)) And 65535) * 65536^
            Exit Sub
        End If
    Loop
End Sub

' SCROLLINFO of a control, or of a window's bar (Bar 0, 1), as text.
Public Function ProbeInfo(ByVal hWnd As LongLong) As String
    Dim i(0 To 6) As Long
    i(0) = 28: i(1) = 23
    Win32.SendMessageW hWnd, 234, 0, VarPtr(i(0))
    ProbeInfo = i(2) & ".." & i(3) & "/" & i(4) & "@" & i(5) & "^" & i(6)
End Function

Public Function ProbeSetInfo(ByVal hWnd As LongLong, ByVal Mask As Long, ByVal Least As Long, ByVal Most As Long, ByVal Page As Long, ByVal Pos As Long, Optional ByVal Redraw As Long = 1) As Long
    Dim i(0 To 6) As Long
    i(0) = 28: i(1) = Mask: i(2) = Least: i(3) = Most: i(4) = Page: i(5) = Pos
    ProbeSetInfo = Win32.SendMessageW(hWnd, 233, Redraw, VarPtr(i(0)))
End Function

' What the window has on the (hidden) screen, as letters.
Public Sub ProbeScreen(ByVal Title As String, ByVal K As Long)
    Dim r(0 To 3) As Long, dc As LongLong
    ProbeClear
    Win32.GetWindowRect BenchBox(K), VarPtr(r(0))
    dc = Win32.GetWindowDC(BenchBox(K))
    Win32.BitBlt ProbeDc, 0, 0, r(2) - r(0), r(3) - r(1), dc, 0, 0, &HCC0020
    Win32.ReleaseDC BenchBox(K), dc
    ProbeShow Title, r(2) - r(0), r(3) - r(1)
End Sub

' Moves the hidden window so that the place X, Y of a control is where the mouse is just now.
Public Sub ProbeUnderMouse(ByVal K As Long, ByVal X As Long, ByVal Y As Long)
    Dim p(0 To 1) As Long, r(0 To 3) As Long, t(0 To 3) As Long
    Win32.GetCursorPos VarPtr(p(0))
    Win32.GetWindowRect BenchBox(K), VarPtr(r(0))
    Win32.GetWindowRect BenchTop, VarPtr(t(0))
    Win32.SetWindowPos BenchTop, 0, t(0) + p(0) - r(0) - X, t(1) + p(1) - r(1) - Y, 0, 0, 21
End Sub

Public Function ProbeTime() As Long
    ProbeTime = GetTickCount64() And &H7FFFFFFF
End Function

' ---------------------------------------------------------------- the edges of windows

Private Declare Function SetWindowTheme Lib "uxtheme" (ByVal hWnd As LongPtr, ByVal App As LongPtr, ByVal Ids As LongPtr) As Long

' A window with these styles, its edges Windows' own (0) or ours (1); classic look.
Private Declare Function SetClassLongPtrW Lib "user32" (ByVal hWnd As LongPtr, ByVal I As Long, ByVal V As LongPtr) As LongPtr
Public Sub ProbeFrames(ByVal Style As Long, ByVal ExStyle As Long, ByVal W As Long, ByVal H As Long)
    Dim k As Long
    For k = 0 To 1
        If BenchBox(k) <> 0 Then Win32.DestroyWindow BenchBox(k)
        BenchBox(k) = Win32.CreateWindowExW(ExStyle, StrPtr(IIfText(k)), 0, Style Or &H40000000, 10, 10, W, H, BenchHost(k), 77, SysInstance(), 0)
        If ProbeInFrame Then SetClassLongPtrW BenchBox(k), -10, 16      ' (a ground, COLOR_3DFACE)
        SetWindowTheme BenchBox(k), StrPtr(" "), StrPtr(" ")
        Win32.SetWindowPos BenchBox(k), 0, 0, 0, 0, 0, &H27
        Win32.ShowWindow BenchBox(k), 4
    Next
End Sub

Private Function IIfText(ByVal K As Long) As String
    If K Then IIfText = "UBE.Frame" Else IIfText = "UBE.Plain"
End Function

Public Function ProbePlainProc(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    If Msg = 276 Or Msg = 277 Then FrameAsks hWnd, 0, Msg - 276, W: Exit Function
    ProbePlainProc = Win32.DefWindowProcW(hWnd, Msg, W, L)
End Function

Public Function ProbeFrameProc(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Dim r(0 To 3) As Long, dc As LongLong, p(0 To 1) As Long
    Select Case Msg
    Case 131                                       ' WM_NCCALCSIZE
        FrameInsets hWnd, Win32.GetWindowLongPtrW(hWnd, -16), Win32.GetWindowLongPtrW(hWnd, -20), r
        MemLong(L) = MemLong(L) + r(0): MemLong(L + 4) = MemLong(L + 4) + r(1)
        MemLong(L + 8) = MemLong(L + 8) - r(2): MemLong(L + 12) = MemLong(L + 12) - r(3)
        If MemLong(L + 8) < MemLong(L) Then MemLong(L + 8) = MemLong(L)
        If MemLong(L + 12) < MemLong(L + 4) Then MemLong(L + 12) = MemLong(L + 4)
        Exit Function
    Case 133                                       ' WM_NCPAINT
        dc = Win32.GetWindowDC(hWnd)
        FramePaint hWnd, dc
        Win32.ReleaseDC hWnd, dc
        Exit Function
    Case 791
        If L And 2 Then
            FramePaint hWnd, W
            ProbeFrameProc = Win32.DefWindowProcW(hWnd, Msg, W, L And Not 2)
            Exit Function
        End If
    Case 132                                       ' WM_NCHITTEST
        Win32.GetWindowRect hWnd, VarPtr(r(0))
        ProbeFrameProc = FrameHit(hWnd, MemInteger(VarPtr(L)) - r(0), MemInteger(VarPtr(L) + 2) - r(1))
        Exit Function
    Case 130: FrameGone hWnd                       ' WM_NCDESTROY
    Case 276, 277: FrameAsks hWnd, 1, Msg - 276, W: Exit Function
    Case Else
        If FrameMouse(hWnd, Msg, W, L) Then Exit Function
    End Select
    ProbeFrameProc = Win32.DefWindowProcW(hWnd, Msg, W, L)
End Function

' Where the client area is in the window, as text.
Public Function ProbeInsets(ByVal K As Long) As String
    Dim r(0 To 3) As Long, c(0 To 3) As Long, p(0 To 1) As Long
    Win32.GetWindowRect BenchBox(K), VarPtr(r(0))
    Win32.GetClientRect BenchBox(K), VarPtr(c(0))
    Win32.ClientToScreen BenchBox(K), VarPtr(p(0))
    ProbeInsets = p(0) - r(0) & "," & p(1) - r(1) & "," & r(2) - p(0) - c(2) & "," & r(3) - p(1) - c(3)
End Function

' What is hit at a place of the window.
Public Function ProbeHit(ByVal K As Long, ByVal X As Long, ByVal Y As Long) As Long
    Dim r(0 To 3) As Long
    Win32.GetWindowRect BenchBox(K), VarPtr(r(0))
    ProbeHit = Win32.SendMessageW(BenchBox(K), 132, 0, ((X + r(0)) And 65535) Or ((Y + r(1)) And 65535) * 65536^)
End Function

Private Declare Function ShowScrollBar Lib "user32" (ByVal hWnd As LongPtr, ByVal Bar As Long, ByVal Show As Long) As Long

' The bars of a window's edge: Windows' own (0) or ours (1).
Public Function ProbeSetBar(ByVal K As Long, ByVal Bar As Long, ByVal Mask As Long, ByVal Least As Long, ByVal Most As Long, ByVal Page As Long, ByVal Pos As Long, _
    ByVal Redraw As Long) As Long
    Dim i(0 To 6) As Long
    i(0) = 28: i(1) = Mask: i(2) = Least: i(3) = Most: i(4) = Page: i(5) = Pos
    If K Then
        ProbeSetBar = FrameSetInfo(BenchBox(1), Bar, VarPtr(i(0)), Redraw)
    Else
        ProbeSetBar = Win32.SetScrollInfo(BenchBox(0), Bar, VarPtr(i(0)), Redraw)
        If Mask And 8 Then Win32.SetWindowPos BenchBox(0), 0, 0, 0, 0, 0, &H37        ' (Windows gives the bar its room only then)
    End If
End Function

Public Function ProbeBar(ByVal K As Long, ByVal Bar As Long) As String
    Dim i(0 To 6) As Long, r As Long
    i(0) = 28: i(1) = 23
    If K Then r = FrameGetInfo(BenchBox(1), Bar, VarPtr(i(0))) Else r = Win32.GetScrollInfo(BenchBox(0), Bar, VarPtr(i(0)))
    ProbeBar = i(2) & ".." & i(3) & "/" & i(4) & "@" & i(5) & "^" & i(6) & "=" & r
End Function

Public Sub ProbeShowBar(ByVal K As Long, ByVal Bar As Long, ByVal Show As Long)
    If K Then FrameShowBar BenchBox(1), Bar, Show <> 0 Else ShowScrollBar BenchBox(0), Bar, Show
End Sub

' A window is asked by its own scroll bar (Bar 0, 1).
Private Sub FrameAsks(ByVal hWnd As LongLong, ByVal K As Long, ByVal Bar As Long, ByVal W As LongLong)
    Dim i(0 To 6) As Long, v As LongLong
    BenchLog(K) = BenchLog(K) & IIf(Bar = 0, " h(", " v(") & (W And 65535) & "," & ((W \ 65536) And 65535) & ")"
    If BenchSnap Then If (W And 65535) <> 8 Then BenchLog(K) = BenchLog(K) & "#" & ProbeSeen(K)
    If Not BenchObey Then Exit Sub
    i(0) = 28: i(1) = 23
    If K Then FrameGetInfo hWnd, Bar, VarPtr(i(0)) Else Win32.GetScrollInfo hWnd, Bar, VarPtr(i(0))
    v = i(5)
    Select Case W And 65535
    Case 0: v = v - 1
    Case 1: v = v + 1
    Case 2: v = v - i(4)
    Case 3: v = v + i(4)
    Case 4, 5: v = i(6)
    Case Else: Exit Sub
    End Select
    If v < i(2) Then v = i(2)
    If v > i(3) Then v = i(3)
    ProbeSetBar K, Bar, 4, 0, 0, 0, v, 1
End Sub

Private Sub FramePlace(P() As String)
    Dim r(0 To 3) As Long, c(0 To 1) As Long
    Win32.GetWindowRect BenchBox(mWho), VarPtr(r(0))
    If Val(P(0)) <> 161 And Val(P(0)) <> 163 Then
        Win32.ClientToScreen BenchBox(mWho), VarPtr(c(0))
        ' Windows takes the places of the later messages, counted from the client area, as if counted from the window's corner
        If mWho = 1 Then P(2) = CStr(Val(P(2)) + r(0) - c(0)): P(3) = CStr(Val(P(3)) + r(1) - c(1))
    End If
    P(2) = CStr(Val(P(2)) + r(0) - c(0)): P(3) = CStr(Val(P(3)) + r(1) - c(1))
End Sub

' ---------------------------------------------------------------- tool tips

Private Declare Sub Sleep Lib "kernel32" (ByVal Ms As Long)
Private Declare Function GetObjectW Lib "gdi32" (ByVal H As LongPtr, ByVal C As Long, ByVal P As LongPtr) As Long
Private mTip(0 To 1) As LongLong

Public Function ProbeTipStart(ByVal K As Long, Optional ByVal Wide As Long = 32767) As LongLong
    Dim kind As String
    kind = IIf(K = 0, "tooltips_class32", "UBE.Tip")
    Win32.InitCommonControls
    If mTip(K) <> 0 Then Win32.DestroyWindow mTip(K)
    mTip(K) = Win32.CreateWindowExW(8, StrPtr(kind), 0, &H80000003, 0, 0, 0, 0, BenchTop, 0, SysInstance(), 0)
    Win32.SendMessageW mTip(K), 1048, 0, Wide
    ProbeTipStart = mTip(K)
End Function

Public Function ProbeTipSend(ByVal K As Long, ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong) As LongLong
    ProbeTipSend = Win32.SendMessageW(mTip(K), Msg, W, L)
End Function

Public Function ProbeTipTool(ByVal K As Long, ByVal Msg As Long, ByVal Id As Long, ByVal Text As String) As LongLong
    Dim t(0 To 6) As LongLong
    MemLong(VarPtr(t(0))) = 56
    t(1) = BenchHost(0): t(2) = Id: t(4) = &H7FFF00007FFF^: t(6) = StrPtr(Text)
    ProbeTipTool = Win32.SendMessageW(mTip(K), Msg, 0, VarPtr(t(0)))
End Function

Public Sub ProbeTipRelay(ByVal K As Long, ByVal Msg As Long, ByVal X As Long, ByVal Y As Long)
    Dim m(0 To 5) As LongLong
    m(0) = BenchHost(0): m(1) = Msg: m(3) = X Or Y * 65536^
    MemLong(VarPtr(m(4))) = GetTickCount64() And &H7FFFFFFF
    Win32.SendMessageW mTip(K), 1031, 0, VarPtr(m(0))
End Sub

' Whether it is seen, its size, and its place from the pointer.
Public Function ProbeTipState(ByVal K As Long) As String
    Dim r(0 To 3) As Long, p(0 To 1) As Long
    Win32.GetWindowRect mTip(K), VarPtr(r(0))
    Win32.GetCursorPos VarPtr(p(0))
    ProbeTipState = IIf(Win32.IsWindowVisible(mTip(K)), "shown ", "hidden ") & r(2) - r(0) & "x" & r(3) - r(1) & " at " & r(0) - p(0) & "," & r(1) - p(1)
End Function

Public Sub ProbePump(ByVal Ms As Long)
    Dim m(0 To 5) As LongLong, till As LongLong
    till = GetTickCount64() + Ms
    Do While GetTickCount64() < till
        Do While Win32.PeekMessageW(VarPtr(m(0)), 0, 0, 0, 1): Win32.DispatchMessageW VarPtr(m(0)): Loop
        Sleep 1
    Loop
End Sub

Public Sub ProbeTipShow(ByVal K As Long)
    Dim r(0 To 3) As Long, dc As LongLong
    ProbeClear
    Win32.GetWindowRect mTip(K), VarPtr(r(0))
    dc = Win32.GetWindowDC(mTip(K))
    Win32.BitBlt ProbeDc, 0, 0, r(2) - r(0), r(3) - r(1), dc, 0, 0, &HCC0020
    Win32.ReleaseDC mTip(K), dc
    ProbeShow "tip", r(2) - r(0), r(3) - r(1)
End Sub

Public Function ProbeTipFacts(ByVal K As Long) As String
    Dim f As LongLong, l(0 To 22) As Long
    f = Win32.SendMessageW(mTip(K), 49, 0, 0)
    If f <> 0 Then GetObjectW f, 92, VarPtr(l(0))
    ProbeTipFacts = "style " & Hex$(Win32.GetWindowLongPtrW(mTip(K), -16)) & " ex " & Hex$(Win32.GetWindowLongPtrW(mTip(K), -20)) & " class " & Hex$(GetClassLongPtrW(mTip(K), -26)) & _
        " font " & f & " h " & l(0) & " weight " & l(4) & " wnd extra " & GetClassLongPtrW(mTip(K), -18)
End Function

' ---------------------------------------------------------------- a pointer of our own: this program's calls of GetCursorPos are led to FakePos

Private Declare Function GetModuleHandleW Lib "kernel32" (ByVal Name As LongPtr) As LongPtr
Private Declare Function VirtualProtect Lib "kernel32" (ByVal At As LongPtr, ByVal Size As LongPtr, ByVal Kind As Long, ByVal Old As LongPtr) As Long
Private Declare Function GetProcAddress Lib "kernel32" (ByVal hModule As LongPtr, ByVal lpProcName As LongPtr) As LongPtr
Public ProbeX As Long
Public ProbeY As Long

Private Function FakePos(ByVal P As LongPtr) As Long
    MemLong(P) = ProbeX: MemLong(P + 4) = ProbeY
    FakePos = 1
End Function

Private Function FakeMessagePos() As LongPtr
    FakeMessagePos = (ProbeX And 65535) Or (ProbeY And 65535) * 65536^
End Function

Public Sub ProbeFakePointer()
    Dim u As LongLong, c As String, m As String, s As String
    u = GetModuleHandleW(StrPtr("user32.dll"))
    c = StrConv("GetCursorPos" & vbNullChar, vbFromUnicode): m = StrConv("GetMessagePos" & vbNullChar, vbFromUnicode)
    s = Lead(GetModuleHandleW(0), GetProcAddress(u, StrPtr(c)), AddressOf FakePos)
    s = s & " " & Lead(GetModuleHandleW(StrPtr("comctl32.dll")), GetProcAddress(u, StrPtr(c)), AddressOf FakePos)
    s = s & " " & Lead(GetModuleHandleW(StrPtr("comctl32.dll")), GetProcAddress(u, StrPtr(m)), AddressOf FakeMessagePos)
    Console.WriteLine "led: " & s
End Sub

' Changes the entries of a module's table of imports that are Old; how many.
Private Function Lead(ByVal Base As LongLong, ByVal Old As LongLong, ByVal Now As LongLong) As Long
    Dim d As LongLong, t As LongLong, was As Long
    d = Base + MemLong(Base + MemLong(Base + 60) + 144)
    Do While MemLong(d + 12) <> 0
        t = Base + MemLong(d + 16)
        Do While MemLongLong(t) <> 0
            If MemLongLong(t) = Old Then
                VirtualProtect t, 8, 4, VarPtr(was)
                MemLongLong(t) = Now
                Lead = Lead + 1
            End If
            t = t + 8
        Loop
        d = d + 20
    Loop
End Function

Private Sub ProbeRelayHere(ByVal K As Long, ByVal Msg As Long)
    Dim r(0 To 3) As Long
    Win32.GetWindowRect BenchHost(0), VarPtr(r(0))
    ProbeTipRelay K, Msg, ProbeX - r(0), ProbeY - r(1)
End Sub

' Plays steps on tip K: "a:text" adds the tool, "d" removes it, "m:x:y" moves the pointer and tells, "p:x:y" moves only the pointer, "e:msg" tells a message,
' "w:ms" waits, "c:n" sets a cursor of Windows, "k:name" destroys. What changes meanwhile is told, with the time since the last step.
Public Function ProbeTipPlay(ByVal K As Long, ByVal Steps As String) As String
    Dim s() As String, p() As String, i As Long, t0 As LongLong, t As String, last As String, out As String, till As LongLong
    s = Split(Steps, " ")
    For i = 0 To UBound(s)
        p = Split(s(i), ":")
        t0 = GetTickCount64(): till = t0
        out = out & vbLf & s(i) & " "
        Select Case p(0)
        Case "a": ProbeTipTool K, 1074, 1, Replace(Replace(p(1), "_", " "), "|", vbCrLf)
        Case "d": ProbeTipTool K, 1075, 1, ""
        Case "m": ProbeX = Val(p(1)): ProbeY = Val(p(2)): ProbeRelayHere K, 512
        Case "p": ProbeX = Val(p(1)): ProbeY = Val(p(2))
        Case "e": ProbeRelayHere K, Val(p(1))
        Case "s": Win32.SetWindowPos BenchTop, 0, Val(p(1)), Val(p(2)), 0, 0, 21
        Case "c": Win32.SetCursor Win32.LoadCursorW(0, Val(p(1)))
        Case "w": till = t0 + Val(p(1))
        End Select
        Do
            t = ProbeTipState(K)
            If t <> last Then out = out & " +" & GetTickCount64() - t0 & "(" & t & ")": last = t
            If GetTickCount64() >= till Then Exit Do
            ProbePump 5
        Loop
    Next
    ProbeTipPlay = out
End Function

' Lets tip K appear with the pointer at X, Y of the screen: its size, place and picture.
Public Function ProbeTipOnce(ByVal K As Long, ByVal Text As String, ByVal X As Long, ByVal Y As Long, ByVal Wide As Long) As String
    Dim r(0 To 3) As Long, n As Long, dc As LongLong, i As Long, h As LongLong, w As Long, t As Long, u As Long
    Win32.SetWindowPos BenchTop, 0, X - 200, Y - 300, 0, 0, 21
    Win32.SetCursor Win32.LoadCursorW(0, 32512)
    ProbeX = X: ProbeY = Y
    ProbeTipSend K, 1048, 0, Wide
    ProbeTipTool K, 1074, 1, Text
    ProbeRelayHere K, 512
    Do While n < 80 And Win32.IsWindowVisible(mTip(K)) = 0: ProbePump 10: n = n + 1: Loop
    ProbePump 150
    Win32.GetWindowRect mTip(K), VarPtr(r(0))
    ProbeTipOnce = IIf(Win32.IsWindowVisible(mTip(K)), "", "hidden ") & r(2) - r(0) & "x" & r(3) - r(1) & " at " & r(0) & "," & r(1)
    If Win32.IsWindowVisible(mTip(K)) Then
        w = r(2) - r(0): h = r(3) - r(1)
        t = IIf(w > SIDE, SIDE, w): u = IIf(h > SIDE, SIDE, h)
        dc = Win32.GetWindowDC(mTip(K))
        Win32.BitBlt ProbeDc, 0, 0, t, u, dc, 0, 0, &HCC0020
        Win32.ReleaseDC mTip(K), dc
        Win32.GdiFlush
        h = 0
        For n = 0 To u - 1: For i = 0 To t - 1: h = (h * 31 + (MemLong(mBits + (n * SIDE + i) * 4) And &HFFFFFF)) And &HFFFFFFFFFF^: Next: Next
        ProbeTipOnce = ProbeTipOnce & " #" & Hex$(h)
    End If
    ProbeTipTool K, 1075, 1, ""
End Function

' Plays the steps one by one; the state after each.
Public Function ProbeTipEnds(ByVal K As Long, ByVal Steps As String) As String
    Dim s() As String, i As Long, t As String
    s = Split(Steps, " ")
    For i = 0 To UBound(s)
        ProbeTipPlay K, s(i)
        t = ProbeTipState(K)
        ProbeTipEnds = ProbeTipEnds & " | " & s(i) & " " & IIf(Left$(t, 6) = "hidden", "-", t)
    Next
End Function
