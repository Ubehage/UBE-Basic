Attribute VB_Name = "ListBench"
' Runs lines of commands on Windows' control and then on ours, in the same place, and compares after each line the answer, what the parent
' was told, the state and the pixels on the (hidden) screen. A line that differs is reported with the shortest list of lines that shows it.
Option Explicit

Private Declare Function RedrawWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal R As LongPtr, ByVal Rgn As LongPtr, ByVal Flags As Long) As Long
Private Declare Function GetWindowDC Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
Private Declare Function GetWindowW Lib "user32" Alias "GetWindow" (ByVal hWnd As LongPtr, ByVal Cmd As Long) As LongPtr
Private Declare Function SetKeyboardState Lib "user32" (ByVal Keys As LongPtr) As Long
Private Declare Function QueryPerformanceCounter Lib "kernel32" (ByVal P As LongPtr) As Long

Private Declare Function HideCaret Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function ShowCaret Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function GetGUIThreadInfo Lib "user32" (ByVal Thread As Long, ByVal P As LongPtr) As Long

Public LbQuiet As Boolean         ' redrawing is off: no pixels are compared
Public LbHost As LongLong
Public LbBox As LongLong
Public LbMode As Long             ' how the parent answers: 1 colors, 2 own colors that differ from the brush, 4 WM_VKEYTOITEM ...
Public LbHeld As Boolean
Public LbLog As String
Public LbDraws As Boolean         ' WM_DRAWITEM is written down too
Public LbKind As Long             ' 0 a list box, 1 a combo box
Private mDc As LongLong
Private mBits As LongLong
Private mBrush As LongLong
Private mSeed As LongLong
Private Const WIDE As Long = 260
Private Const HIGH As Long = 240

Public Sub LbStart()
    Dim h(0 To 9) As Long, bmp As LongLong
    Register "Lb.Host", AddressOf LbHostProc
    LbHost = Win32.CreateWindowExW(0, StrPtr("Lb.Host"), 0, &H52000000, 0, 0, 500, 600, BenchTop, 0, SysInstance(), 0)
    h(0) = 40: h(1) = WIDE: h(2) = -HIGH: h(3) = &H200001
    mDc = Win32.CreateCompatibleDC(0)
    bmp = Win32.CreateDIBSection(mDc, VarPtr(h(0)), 0, VarPtr(mBits), 0, 0)
    Win32.SelectObject mDc, bmp
    mBrush = Win32.CreateSolidBrush(&HC0FFC0)
End Sub

' What the combo box says that its text is.
Private Function TextNow() As String
    Dim b(0 To 999) As Byte, s As LongLong
    If (Win32.GetWindowLongPtrW(LbBox, -16) And &H200) = 0 And (Win32.GetWindowLongPtrW(LbBox, -16) And &H30) <> 0 Then Exit Function      ' (rubbish)
    s = VarPtr(b(0))
    Win32.SendMessageW LbBox, 13, 400, s
    Do While MemInteger(s) <> 0: TextNow = TextNow & ChrW$(MemInteger(s)): s = s + 2: Loop
End Function

' An item's data, or for a text its first letters: its address differs.
Private Function Known(ByVal Data As LongLong) As LongLong
    Known = Data
    If Data > 65535 Then Known = 65536 + MemInteger(Data): If MemInteger(Data) <> 0 Then Known = Known * 256 + MemInteger(Data + 2)
End Function

Private Function LbHostProc(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Dim r(0 To 3) As Long, s As String, saved As Long
    Select Case Msg
    Case 273
        LbLog = LbLog & " cmd" & ((W \ 65536) And 65535)
        If (W And 65535) <> 77 Or (L <> LbBox And LbBox <> 0) Then LbLog = LbLog & "?" & (W And 65535)
        If LbKind = 1 And L = LbBox Then LbLog = LbLog & "[" & TextNow() & "," & Win32.SendMessageW(L, &H147, 0, 0) & "]"
    Case 43                                                  ' WM_DRAWITEM
        MemCopy VarPtr(r(0)), L + 40, 16
        If MemLong(L + 8) = -1 And r(1) = r(3) Then LbHostProc = 1: Exit Function
        If LbDraws Then LbLog = LbLog & " draw(" & MemLong(L) & "," & MemLong(L + 4) & "," & MemLong(L + 8) & "," & MemLong(L + 12) & "," & Hex$(MemLong(L + 16)) & "," & IIf(MemLongLong(L + 24) = LbBox, "", "?") & _
            r(0) & "," & r(1) & "," & r(2) & "," & r(3) & "," & MemLongLong(L + 56) & ")"
        Win32.FillRect MemLongLong(L + 32), VarPtr(r(0)), Win32.GetSysColorBrush(IIf((MemLong(L + 16) And 1) <> 0, 13, 5))
        s = MemLong(L + 8) & ":" & MemLongLong(L + 56) & ":" & Hex$(MemLong(L + 16))
        If MemLong(L + 8) >= 0 Then
            saved = Win32.SaveDC(MemLongLong(L + 32))
            Win32.IntersectClipRect MemLongLong(L + 32), r(0), r(1), r(2), r(3)
            Win32.TextOutW MemLongLong(L + 32), r(0) + 3, r(1) + 1, StrPtr(s), Len(s)
            Win32.RestoreDC MemLongLong(L + 32), saved
        End If
        If (MemLong(L + 16) And 16) <> 0 Then Win32.DrawFocusRect MemLongLong(L + 32), VarPtr(r(0))
        LbHostProc = 1: Exit Function
    Case 44                                                  ' WM_MEASUREITEM
        LbLog = LbLog & " measure(" & MemLong(L) & "," & MemLong(L + 4) & "," & MemLong(L + 8) & "," & MemLong(L + 16) & "," & IIf(MemLongLong(L + 24) > 65535, "text", MemLongLong(L + 24)) & ")"
        If (LbMode And 16) <> 0 Then
            If (LbMode And 32) <> 0 And MemLong(L + 8) >= 0 Then MemLong(L + 16) = 11 + MemLong(L + 8) * 5 Mod 13 Else MemLong(L + 16) = 17
            LbHostProc = 1: Exit Function
        End If
    Case 45                                                  ' WM_DELETEITEM
        LbLog = LbLog & " del(" & MemLong(L) & "," & MemLong(L + 4) & "," & MemLong(L + 8) & "," & MemLongLong(L + 24) & ")"
    Case 57                                                  ' WM_COMPAREITEM
        If (Known(MemLongLong(L + 40)) > 65535 Or Known(MemLongLong(L + 24)) > 65535) And (MemLong(L + 32) < 0 Or LbKind = 1) Then LbHostProc = 1: Exit Function      ' (looking for a text)
        LbLog = LbLog & " cmp(" & MemLong(L) & "," & MemLong(L + 4) & "," & MemLong(L + 16) & "," & Known(MemLongLong(L + 24)) & "," & MemLong(L + 32) & "," & Known(MemLongLong(L + 40)) & ")"
        LbHostProc = Sgn(Known(MemLongLong(L + 24)) - Known(MemLongLong(L + 40))): Exit Function
    Case 46                                                  ' WM_VKEYTOITEM
        LbLog = LbLog & " vkey(" & (W And 65535) & "," & (W \ 65536) & ")"
        LbHostProc = -1
        If (LbMode And 4) <> 0 Then If (W And 65535) = 33 Then LbHostProc = -2 Else If (W And 65535) = 34 And Win32.SendMessageW(L, &H18B, 0, 0) > 3 Then LbHostProc = 3
        Exit Function
    Case 47                                                  ' WM_CHARTOITEM
        LbLog = LbLog & " char(" & (W And 65535) & "," & (W \ 65536) & ")"
        LbHostProc = -1
        If (LbMode And 4) <> 0 Then If (W And 65535) = 97 Then LbHostProc = -2 Else If (W And 65535) = 98 And Win32.SendMessageW(L, &H18B, 0, 0) > 4 Then LbHostProc = 4
        Exit Function
    Case 276, 277: LbLog = LbLog & IIf(Msg = 276, " hs(", " vs(") & W & ")"
    Case 307, 308, 312                                       ' WM_CTLCOLOR...
        If LbDraws Then LbLog = LbLog & " color" & Msg
        If (LbMode And 3) <> 0 Then
            Win32.SetTextColor W, 192
            Win32.SetBkColor W, IIf((LbMode And 2) <> 0, &HFF80FF, &HC0FFC0)
            LbHostProc = mBrush: Exit Function
        End If
    Case 123: LbLog = LbLog & " menu(" & L & ")"
    Case 522, 526: LbLog = LbLog & " wheel(" & W & ")"
    Case 256 To 261: LbLog = LbLog & " key" & Msg & "(" & W & ")"
    End Select
    LbHostProc = Win32.DefWindowProcW(hWnd, Msg, W, L)
End Function

' 0 none, 1 the bench's, else a font of that height; its name after the other numbers.
Private Function FontOf(ByVal N As Long, P() As String) As LongLong
    Dim s As String
    If N = 1 Then FontOf = BenchFont
    If N = 0 Or N = 1 Then Exit Function
    s = "MS Sans Serif"
    If UBound(P) > 2 Then s = Replace(P(3), "_", " ")
    FontOf = Win32.CreateFontW(N, 0, 0, 0, 400, 0, 0, 0, 0, 0, 0, 0, 0, StrPtr(s))
End Function

' ---------------------------------------------------------------- one line

Private Function Num(P() As String, ByVal I As Long) As LongLong
    If I <= UBound(P) Then Num = CLngLng(P(I))
End Function

Private Sub Hold(ByVal Shift As Long)
    Dim keys(0 To 255) As Byte
    If (Shift And 1) <> 0 Then keys(16) = 128: keys(160) = 128
    If (Shift And 2) <> 0 Then keys(17) = 128: keys(162) = 128
    If (Shift And 4) <> 0 Then keys(18) = 128: keys(164) = 128
    If (Shift And 8) <> 0 Then keys(1) = 128
    SetKeyboardState VarPtr(keys(0))
End Sub

Private Function Target(ByVal Part As Long) As LongLong
    Dim i(0 To 7) As LongLong
    Target = LbBox
    If Part = 0 Then Exit Function
    MemLong(VarPtr(i(0))) = 64
    Win32.SendMessageW LbBox, &H164, 0, VarPtr(i(0))
    Target = i(5 + Part)
End Function

Private Sub LbPump()
    Dim q(0 To 5) As LongLong
    Do While Win32.PeekMessageW(VarPtr(q(0)), 0, 0, 0, 1) <> 0
        If MemLong(VarPtr(q(1))) <> 275 Then Win32.DispatchMessageW VarPtr(q(0))        ' (no timers: T sends those)
    Loop
End Sub

' Lets the time go by. Gives when a timer came (t) and when another item was at the top, in milliseconds.
Private Function Wait(ByVal Ms As Long, ByVal List As LongLong) As String
    Dim q(0 To 5) As LongLong, from As Double, now1 As Long, top As Long, n As Long
    from = Timer: top = Win32.SendMessageW(List, &H18E, 0, 0)
    Do
        If Win32.PeekMessageW(VarPtr(q(0)), 0, 0, 0, 1) <> 0 Then
            If MemLong(VarPtr(q(1))) = 275 Then Wait = Wait & " " & IIf(q(0) = List, "L", "x") & q(2) & "," & MemLongLong(VarPtr(q(3))) & "@" & CLng((Timer - from) * 1000)
            Win32.DispatchMessageW VarPtr(q(0))
            n = Win32.SendMessageW(List, &H18E, 0, 0)
            If n <> top Then Wait = Wait & ":" & n
            top = n
        End If
        now1 = (Timer - from) * 1000
    Loop While now1 < Ms
End Function

' One colour over all of a window, and it draws itself again. What it does not draw is that colour then, never what was on the screen.
Private Sub FillWindow(ByVal hWnd As LongLong)
    Dim r(0 To 3) As Long, dc As LongLong
    r(2) = 2000: r(3) = 2000
    dc = GetWindowDC(hWnd)
    Win32.FillRect dc, VarPtr(r(0)), Win32.GetSysColorBrush(15)
    Win32.ReleaseDC hWnd, dc
    RedrawWindow hWnd, 0, 0, &H585
End Sub

' \uxxxx: that character.
Private Function Unicode(ByVal Text As String) As String
    Dim i As Long
    i = InStr(Text, "\u")
    Do While i > 0
        Text = Strings.Left$(Text, i - 1) & ChrW$(CLng("&H" & Mid$(Text, i + 2, 4))) & Mid$(Text, i + 6)
        i = InStr(Text, "\u")
    Loop
    Unicode = Text
End Function

' Does one line and gives the answer as text. K: 0 Windows' control, 1 ours.
Public Function LbDo(ByVal K As Long, ByVal Cmd As String) As String
    Dim p() As String, t As String, i As LongLong, r(0 To 3) As Long, b() As Byte, size(0 To 1) As LongLong, h As LongLong, n As LongLong, s As LongLong
    i = InStr(Cmd, ";")
    If i > 0 Then t = Unicode(Mid$(Cmd, i + 1)): Cmd = Trim$(Strings.Left$(Cmd, i - 1))
    p = Split(Cmd, " ")
    Select Case p(0)
    Case "N"                       ' N style ex width height mode kind draws
        If LbBox <> 0 Then Win32.DestroyWindow LbBox
        LbMode = Num(p, 5): LbKind = Num(p, 6): LbDraws = Num(p, 7) <> 0
        LbLog = ""
        LbQuiet = False: LbHeld = False
        FillWindow LbHost
        If LbKind = 0 Then t = IIf(K = 0, "LISTBOX", "UBE.ListBox") Else t = IIf(K = 0, "COMBOBOX", "UBE.ComboBox")
        LbBox = Win32.CreateWindowExW(Num(p, 2), StrPtr(t), StrPtr("caption"), Num(p, 1) Or &H50000000, 10, 10, Num(p, 3), Num(p, 4), LbHost, 77, SysInstance(), 0)
        If LbBox = 0 Then LbDo = "no window": Exit Function
        FillWindow LbBox
        LbPump
    Case "M"                       ' M msg w l [;text]
        If Num(p, 1) >= 384 And Num(p, 1) <= 425 And Win32.GetCapture() = LbBox Then Win32.SendMessageW LbBox, 514, 0, 0       ' (not while the button is held)
        If LbKind = 1 And Win32.GetCapture() = LbBox Then Win32.SendMessageW LbBox, 514, 0, 0
        ' (the item that Esc goes back to stays the same one in ours, not its number)
        If LbKind = 1 And Num(p, 1) = 339 Then Win32.SendMessageW LbBox, 335, 0, 0
        If LbKind = 1 Then If Num(p, 1) = 324 Or Num(p, 1) = 330 Or Num(p, 1) = 331 Or (Num(p, 1) = 323 And (Win32.GetWindowLongPtrW(LbBox, -16) And 256) <> 0) Then Win32.SendMessageW LbBox, 335, 0, 0
        If Num(p, 1) = 11 Then LbQuiet = Num(p, 2) = 0
        If t <> "" Or i > 0 Then LbDo = Win32.SendMessageW(LbBox, Num(p, 1), Num(p, 2), StrPtr(t & "")) Else LbDo = Win32.SendMessageW(LbBox, Num(p, 1), Num(p, 2), Num(p, 3))
        If Num(p, 1) = 386 And (Win32.GetWindowLongPtrW(LbBox, -16) And &H200) <> 0 Then Win32.SendMessageW LbBox, &H197, Win32.SendMessageW(LbBox, &H18E, 0, 0), 0
        If Num(p, 1) = 410 Then Win32.InvalidateRect LbBox, 0, 1
        ' (Windows leaves a scroll bar as it was drawn before)
        If Num(p, 1) = 11 And Not LbQuiet Then RedrawWindow LbBox, 0, 0, &H405
        ' (when the bar at the side goes away, Windows leaves the one at the bottom as it was)
        If (Num(p, 1) = 386 Or Num(p, 1) = 388) And LbKind = 0 Then
            n = Win32.SendMessageW(LbBox, &H193, 0, 0)
            If n > 0 Then Win32.SendMessageW LbBox, &H194, n + 1, 0: Win32.SendMessageW LbBox, &H194, n, 0
        End If
    Case "m"                       ' the same to a part: m part msg w l
        LbDo = Win32.SendMessageW(Target(Num(p, 1)), Num(p, 2), Num(p, 3), Num(p, 4))
    Case "f": If LbKind = 1 And Win32.GetCapture() = LbBox Then Win32.SendMessageW LbBox, 514, 0, 0
        Win32.SendMessageW LbBox, 48, FontOf(Num(p, 1), p), Num(p, 2)
        Win32.SendMessageW LbBox, &H197, Win32.SendMessageW(LbBox, &H18E, 0, 0), 0      ' (else Windows' bars are not up to date)
        ' (and the frame of the text part as high as it was)
        If LbKind = 1 Then Win32.GetWindowRect LbBox, VarPtr(r(0)): Win32.SetWindowPos LbBox, 0, 0, 0, r(2) - r(0) + 1, r(3) - r(1), 22: Win32.SetWindowPos LbBox, 0, 0, 0, r(2) - r(0), r(3) - r(1), 22
    Case "G"                       ' G msg w: a text comes back
        ReDim b(0 To 4000)
        LbDo = Win32.SendMessageW(LbBox, Num(p, 1), Num(p, 2), VarPtr(b(0)))
        s = VarPtr(b(0))
        Do While MemInteger(s) <> 0: LbDo = LbDo & ChrW$(MemInteger(s)): s = s + 2: Loop
    Case "R"                       ' R w: LB_GETITEMRECT
        LbDo = Win32.SendMessageW(LbBox, &H198, Num(p, 1), VarPtr(r(0))) & ":" & r(0) & "," & r(1) & "," & r(2) & "," & r(3)
    Case "K"                       ' K key char shift
        If LbHeld Then Exit Function      ' (no keys while the mouse button is held on the list)
        Hold Num(p, 3)
        h = Win32.GetFocus()
        If LbKind = 1 And Win32.GetCapture() = LbBox Then Win32.SendMessageW LbBox, 514, 0, 0
        If h <> 0 Then
            If (Num(p, 3) And 4) <> 0 Then
                Win32.SendMessageW h, 260, 18, &H20000001
                Win32.SendMessageW h, 260, Num(p, 1), &H20000001: Win32.SendMessageW h, 261, Num(p, 1), &HE0000001^
                Win32.SendMessageW h, 257, 18, &HC0000001^
                If K = 0 And LbKind = 1 And h <> LbBox Then Win32.SendMessageW h, 258, 0, 1         ' (Windows' text part leaves out the next letter)
            Else
                Win32.SendMessageW h, 256, Num(p, 1), 1
                If Num(p, 2) <> 0 Then Win32.SendMessageW h, 258, Num(p, 2), 1
                Win32.SendMessageW h, 257, Num(p, 1), &HC0000001^
            End If
        End If
        Hold 0
    Case "P"                       ' P part msg shift x y: the mouse
        If Win32.IsWindowVisible(LbBox) = 0 Or Win32.IsWindowEnabled(LbBox) = 0 Then Exit Function
        Hold Num(p, 3) Or IIf(Num(p, 2) = 513 Or Num(p, 2) = 515 Or Num(p, 2) = 512, 8, 0)
        If (Num(p, 2) = 513 Or Num(p, 2) = 515) And Win32.GetCapture() = LbBox Then Win32.SendMessageW LbBox, 514, 0, 0
        n = IIf((Num(p, 3) And 1) <> 0, 4, 0) Or IIf((Num(p, 3) And 2) <> 0, 8, 0)
        If Num(p, 2) <> 514 Then n = n Or 1
        ' (the window that has the mouse gets it)
        If Num(p, 1) = 2 And Num(p, 2) = 513 And LbHeld Then Exit Function
        If Num(p, 1) = 2 And (Num(p, 2) = 513 Or Num(p, 2) = 514) Then LbHeld = Num(p, 2) = 513
        If Num(p, 1) = 2 Then If Win32.IsWindowVisible(Target(2)) = 0 Then Exit Function
        h = Target(Num(p, 1)): r(0) = Num(p, 4): r(1) = Num(p, 5)
        s = Win32.GetCapture()
        If s = 0 And (Num(p, 2) = 513 Or Num(p, 2) = 515) Then
            Win32.GetClientRect h, VarPtr(size(0)): If r(0) < 0 Or r(1) < 0 Or r(0) >= MemLong(VarPtr(size(1))) Or r(1) >= MemLong(VarPtr(size(1)) + 4) Then Exit Function
        End If
        If s <> 0 And s <> h Then
            Win32.ClientToScreen h, VarPtr(r(0)): Win32.ScreenToClient s, VarPtr(r(0)): h = s
        End If
        LbDo = Win32.SendMessageW(h, Num(p, 2), n, (r(0) And 65535) Or CLngLng(r(1) And 65535) * 65536)
        If LbKind = 1 Then LbDo = ""
        Hold 0
    Case "C": Win32.UpdateWindow LbBox: s = Win32.GetDC(LbBox): LbDo = Hex$(Win32.GetPixel(s, Num(p, 1), Num(p, 2))): Win32.ReleaseDC LbBox, s
    Case "Q"                       ' Q item l: LB_SETCARETINDEX, for one that is there
        n = Win32.SendMessageW(LbBox, &H18B, 0, 0)
        If n > 0 And Win32.GetCapture() <> LbBox Then LbDo = Win32.SendMessageW(LbBox, &H19E, Abs(Num(p, 1)) Mod n, Num(p, 2))
    Case "Z": If LbKind = 1 And Win32.GetCapture() = LbBox Then Win32.SendMessageW LbBox, 514, 0, 0
        Win32.SetWindowPos LbBox, 0, 0, 0, Num(p, 1), Num(p, 2), 22
    Case "E": Win32.EnableWindow LbBox, Num(p, 1)
    Case "F": Win32.SetFocus IIf(Num(p, 1) = 0, BenchTop, LbBox)
    Case "V": Win32.ShowWindow LbBox, IIf(Num(p, 1) = 0, 0, 5): RedrawWindow LbBox, 0, 0, &H405
    Case "J": LbDo = Win32.SendMessageW(LbBox, Num(p, 1), Num(p, 2), Num(p, 3))
        Win32.SendMessageW LbBox, &H197, Win32.SendMessageW(LbBox, &H18E, 0, 0), 0
    Case "W": LbPump
    Case "Y": Win32.SetWindowPos BenchTop, 0, 0, IIf(Num(p, 1) = 0, 0, Win32.GetSystemMetrics(1) - Num(p, 1)), 0, 0, 21      ' Y n: the whole bench n above the end of the screen; 0 back
    Case "I": LbDo = Printed(LbBox, Num(p, 1), Num(p, 2))         ' I msg flags
    Case "U": LbDo = Wait(Num(p, 1), Target(Num(p, 2)))              ' U ms part: with its timers, and says when and how far it scrolls
    Case "t"                       ' t stop stop ...: LB_SETTABSTOPS
        For i = 1 To UBound(p): r(i - 1) = CLng(p(i)): Next
        LbDo = Win32.SendMessageW(LbBox, &H192, UBound(p), VarPtr(r(0)))
    Case "L": Win32.SetWindowLongPtrW LbBox, Num(p, 1), Num(p, 2): RedrawWindow LbBox, 0, 0, &H585      ' L index value: another style while it is there
        Win32.SetWindowPos LbBox, 0, 0, 0, 0, 0, 55
    Case "S": Grab LbBox: SaveShot p(1) & IIf(K = 0, "w", "u") & ".bmp"       ' S name: its picture as a file
    Case "X": Win32.DestroyWindow LbBox: LbBox = 0
    Case "T": Win32.SendMessageW LbBox, 275, 65534, 0
    End Select
End Function

' ---------------------------------------------------------------- what is to be the same

' The typing caret: whose, and where.
Private Function CaretSeen() As String
    Dim i(0 To 17) As Long
    i(0) = 72
    GetGUIThreadInfo 0, VarPtr(i(0))
    If i(12) <> 0 Then CaretSeen = " typing" & i(14) & "," & i(15) & "," & i(16) & "," & i(17)
End Function

Private Function Bar(ByVal hWnd As LongLong, ByVal Which As Long) As String
    Dim s(0 To 6) As Long
    If LbQuiet Then Exit Function
    s(0) = 28: s(1) = 7
    If Win32.GetScrollInfo(hWnd, Which, VarPtr(s(0))) <> 0 Then Bar = s(2) & "-" & s(3) & "/" & s(4) & "@" & s(5)
    If Bar = "0-100/0@0" Or Bar = "0-0/1@0" Then Bar = ""
End Function

Private Function Place(ByVal hWnd As LongLong) As String
    Dim r(0 To 3) As Long, c(0 To 3) As Long
    Win32.GetWindowRect hWnd, VarPtr(r(0)): Win32.GetClientRect hWnd, VarPtr(c(0))
    Place = r(0) & "," & r(1) & "," & (r(2) - r(0)) & "," & (r(3) - r(1)) & " c" & c(2) & "," & c(3) & " s" & Hex$(Win32.GetWindowLongPtrW(hWnd, -16) And IIf(hWnd = LbBox, -1, &H3BFFFDFF)) & "," & _
        Hex$(Win32.GetWindowLongPtrW(hWnd, -20) And IIf(hWnd = LbBox, -1, &H7FFFF77))
End Function

' A window that is part of what is tested.
Private Function Named(ByVal What As String, ByVal hWnd As LongLong) As String
    If hWnd = LbBox Then
        Named = What & "box"
    ElseIf LbKind = 1 Then
        If hWnd <> 0 Then If hWnd = Target(1) Then Named = What & "edit" Else If hWnd = Target(2) Then Named = What & "list"
    End If
End Function

Public Function LbState(ByVal hWnd As LongLong) As String
    Dim n As Long, i As Long, b(0 To 99) As Long, s As String
    If hWnd = 0 Then Exit Function
    n = Win32.SendMessageW(hWnd, &H18B, 0, 0)
    LbState = "n" & n & " cur" & Win32.SendMessageW(hWnd, &H188, 0, 0) & " caret" & Win32.SendMessageW(hWnd, &H19F, 0, 0) & " anchor" & _
        Win32.SendMessageW(hWnd, &H19D, 0, 0) & " top" & Win32.SendMessageW(hWnd, &H18E, 0, 0) & " sel"
    n = Win32.SendMessageW(hWnd, &H191, 100, VarPtr(b(0)))
    LbState = LbState & n & "("
    For i = 0 To n - 1: LbState = LbState & b(i) & " ": Next
    LbState = LbState & ") v" & Bar(hWnd, 1) & " h" & Bar(hWnd, 0) & " " & Place(hWnd) & " x" & Win32.SendMessageW(hWnd, &H193, 0, 0) & _
        Named(" focus ", Win32.GetFocus()) & Named(" capture ", Win32.GetCapture()) & CaretSeen()
End Function

Private Function Grab(ByVal hWnd As LongLong) As String
    Dim r(0 To 3) As Long, dc As LongLong, h As LongLong, y As Long, x As Long, p As LongLong
    If Win32.IsWindowVisible(hWnd) = 0 Then Exit Function
    HideCaret hWnd
    If hWnd <> LbBox Then FillWindow hWnd Else Win32.UpdateWindow hWnd
    r(2) = WIDE: r(3) = HIGH
    Win32.FillRect mDc, VarPtr(r(0)), Win32.GetSysColorBrush(15)
    Win32.GetWindowRect hWnd, VarPtr(r(0))
    dc = GetWindowDC(hWnd)
    Win32.BitBlt mDc, 0, 0, r(2) - r(0), r(3) - r(1), dc, 0, 0, &HCC0020
    Win32.ReleaseDC hWnd, dc
    Win32.GdiFlush
    ShowCaret hWnd
    ' (Windows' own scroll bars, and it does not always draw one in full on a list that drops)
    If hWnd <> LbBox And (Win32.GetWindowLongPtrW(hWnd, -16) And &H200000) <> 0 And (Win32.GetWindowLongPtrW(hWnd, -20) And 128) <> 0 Then
        r(0) = r(2) - r(0) - 18: r(2) = r(0) + 18: r(3) = r(3) - r(1): r(1) = 0
        Win32.FillRect mDc, VarPtr(r(0)), Win32.GetSysColorBrush(15)
        Win32.GdiFlush
    End If
    Grab = Sum()
End Function

Private Sub SaveShot(ByVal File As String)
    Dim h(0 To 53) As Byte, b() As Byte, n As Long, f As Long
    f = FreeFile
    n = WIDE * HIGH * 4
    ReDim b(0 To n - 1)
    MemCopy VarPtr(b(0)), mBits, n
    h(0) = 66: h(1) = 77: h(10) = 54: h(14) = 40: h(26) = 1: h(28) = 32
    MemLong(VarPtr(h(18))) = WIDE: MemLong(VarPtr(h(22))) = -HIGH
    Open File For Binary As #f
    Put #f, , h: Put #f, , b
    Close #f
End Sub

Private Function Sum() As String
    Dim y As Long, x As Long, p As LongLong, h As LongLong
    For y = 0 To HIGH - 1
        p = mBits + y * CLngLng(WIDE) * 4
        For x = 0 To WIDE - 1 Step 2
            h = ((h And &H1FFFFFFFFFFF^) * 131071 + (MemLongLong(p + x * 4) And &HFFFFFF00FFFFFF^)) And &HFFFFFFFFFFFFFFF^
            h = h + (h \ 4294967296^)
        Next
    Next
    Sum = Hex$(h)
End Function

' What it draws when it is asked to: Msg 791 WM_PRINT (Flags 4 client, 2 frame, 8 background, 16 children), 792 WM_PRINTCLIENT.
Private Function Printed(ByVal hWnd As LongLong, ByVal Msg As Long, ByVal Flags As Long) As String
    Dim r(0 To 3) As Long, saved As Long
    r(2) = WIDE: r(3) = HIGH
    Win32.FillRect mDc, VarPtr(r(0)), Win32.GetSysColorBrush(15)
    saved = Win32.SaveDC(mDc)
    Win32.SendMessageW hWnd, Msg, mDc, Flags
    Win32.RestoreDC mDc, saved
    Win32.GdiFlush
    Printed = Sum()
End Function

' ---------------------------------------------------------------- a list of lines

' Runs them on control K; what is seen after each one goes in Seen.
Public Sub LbRun(ByVal K As Long, Lines() As String, ByVal N As Long, Seen() As String)
    Dim i As Long, a As String, c As LongLong, full As String
    For i = 0 To N - 1
        LbLog = ""
        a = LbDo(K, Lines(i))
        If LbBox <> 0 Then
            ' (ours must be right without being asked to draw all again)
            If K = 1 Then full = Grab(LbBox)
            RedrawWindow LbBox, 0, 0, &H405              ' (the bars too)
            Win32.InvalidateRect LbBox, 0, 1
            Seen(i) = Grab(LbBox): If K = 1 Then If full <> Seen(i) And Win32.SendMessageW(LbBox, &H157, 0, 0) <= 0 Then Seen(i) = Seen(i) & " NOT DRAWN AGAIN"
            If LbQuiet Then Seen(i) = ""
            If LbKind = 1 Then Seen(i) = CbSeen() & " px" & Seen(i) Else Seen(i) = LbState(LbBox) & " px" & Seen(i)
        End If
        Seen(i) = "=" & a & " told:" & LbLog & " | " & Seen(i)
    Next
    c = Win32.GetCapture()
    If c <> 0 Then Win32.ReleaseCapture
    Win32.DestroyWindow LbBox
    LbBox = 0
    Win32.SetFocus BenchTop
End Sub

' What a combo box and its parts are like.
Private Function CbSeen() As String
    Dim b(0 To 999) As Byte, s As LongLong, r(0 To 3) As Long, a As Long, z As Long, list As LongLong, t As String
    s = VarPtr(b(0))
    CbSeen = Win32.SendMessageW(LbBox, &H146, 0, 0) & " cur" & Win32.SendMessageW(LbBox, &H147, 0, 0) & " top" & Win32.SendMessageW(LbBox, &H15B, 0, 0) & " down" & "" & _
        Win32.SendMessageW(LbBox, &H157, 0, 0) & " high" & Win32.SendMessageW(LbBox, &H154, -1, 0) & "," & Win32.SendMessageW(LbBox, &H154, 0, 0) & " '" & TextNow()
    Win32.SendMessageW LbBox, &H140, VarPtr(a), VarPtr(z)
    Win32.SendMessageW LbBox, &H152, 0, VarPtr(r(0))
    CbSeen = CbSeen & "' mark" & a & "-" & z & " ext" & Win32.SendMessageW(LbBox, &H156, 0, 0) & " drop" & r(0) & "," & r(1) & "," & r(2) & "," & r(3) & " " & Place(LbBox)
    MemLong(VarPtr(b(0))) = 64
    Win32.SendMessageW LbBox, &H164, 0, VarPtr(b(0))
    CbSeen = CbSeen & " button" & MemLong(VarPtr(b(20))) & "," & MemLong(VarPtr(b(24))) & "," & MemLong(VarPtr(b(28))) & "," & MemLong(VarPtr(b(32))) & " " & Hex$(MemLong(VarPtr(b(36))))
    If Target(1) <> LbBox Then CbSeen = CbSeen & " EDIT " & Place(Target(1))
    list = Target(2)
    t = LbState(list)
    If LbKind = 1 Then If Win32.IsWindowVisible(list) = 0 Then t = Strings.Left$(t, InStr(t, " h"))
    ' (the bar of a list that is not to be seen is not up to date in Windows)
    If LbKind = 1 Then If Win32.IsWindowVisible(list) = 0 And InStr(t, " v") > 0 Then t = Strings.Left$(t, InStr(t, " v"))
    CbSeen = CbSeen & " LIST " & IIf(Win32.IsWindowVisible(list) <> 0, "seen ", "") & t
    CbSeen = CbSeen & " listpx" & Grab(list)
End Function

' The first line after which they differ, or -1.
Private Function Differs(Lines() As String, ByVal N As Long, A() As String, B() As String) As Long
    ReDim A(0 To N): ReDim B(0 To N)
    LbRun 0, Lines, N, A
    LbRun 1, Lines, N, B
    For Differs = 0 To N - 1
        If A(Differs) <> B(Differs) Then Exit Function
    Next
    Differs = -1
End Function

' Compares; when they differ, reports the shortest list of lines that still does. True: the same.
Public Function LbCompare(Lines() As String, ByVal N As Long, ByVal What As String) As Boolean
    Dim a() As String, b() As String, first As String, d As Long, i As Long, k As Long, t() As String, e As Long, size As Long, c As Long
    d = Differs(Lines, N, a, b)
    If d < 0 Then LbCompare = True: Exit Function
    first = a(d) & vbCrLf & "  / " & b(d)
    N = d + 1
    size = N \ 2
    Do While size >= 1
        i = 1
        Do While i < N - 1
            ' without the lines i to i + size - 1
            c = size: If i + c > N - 1 Then c = N - 1 - i
            ReDim t(0 To N)
            For k = 0 To i - 1: t(k) = Lines(k): Next
            For k = i + c To N - 1: t(k - c) = Lines(k): Next
            e = Differs(t, N - c, a, b)
            If e >= 0 Then
                N = e + 1
                For k = 0 To N - 1: Lines(k) = t(k): Next
            Else
                i = i + size
            End If
        Loop
        size = size \ 2
    Loop
    d = Differs(Lines, N, a, b)
    Say "DIFFER " & What & ", " & N & " lines"
    For i = 0 To N - 1: Say "  " & Lines(i): Next
    If N > 1 Then Say "  before  : " & a(N - 2)
    If d >= 0 Then Say "  Windows : " & a(d): Say "  ours    : " & b(d) Else Say "  only once: " & first
End Function

' A picture of what a list of lines gives, both controls.
Public Sub LbPicture(Lines() As String, ByVal N As Long, ByVal File As String)
    Dim k As Long, i As Long, a As String, b() As Byte, f As Integer, h As LongLong, dc As LongLong, r(0 To 3) As Long
    For k = 0 To 1
        For i = 0 To N - 1: a = LbDo(k, Lines(i)): Next
        RedrawWindow LbBox, 0, 0, &H405: Win32.InvalidateRect LbBox, 0, 1
        a = Grab(LbBox)
        If LbKind = 1 Then
            h = Target(2)
            If Win32.IsWindowVisible(h) <> 0 Then
                FillWindow h
                Win32.GetWindowRect h, VarPtr(r(0)): dc = GetWindowDC(h)
                Win32.BitBlt mDc, 0, 40, r(2) - r(0), r(3) - r(1), dc, 0, 0, &HCC0020
                Win32.ReleaseDC h, dc: Win32.GdiFlush
            End If
        End If
        ReDim b(0 To 53 + WIDE * HIGH * 4)
        MemInteger(VarPtr(b(0))) = &H4D42: MemLong(VarPtr(b(0)) + 2) = 54 + WIDE * HIGH * 4: MemLong(VarPtr(b(0)) + 10) = 54
        MemLong(VarPtr(b(0)) + 14) = 40: MemLong(VarPtr(b(0)) + 18) = WIDE: MemLong(VarPtr(b(0)) + 22) = -HIGH: MemLong(VarPtr(b(0)) + 26) = &H200001
        MemCopy VarPtr(b(0)) + 54, mBits, WIDE * HIGH * 4
        f = FreeFile
        Open File & k & ".bmp" For Binary Access Write As #f
        Put #f, , b
        Close #f
        Win32.DestroyWindow LbBox: LbBox = 0
    Next
End Sub

' ---------------------------------------------------------------- random lines

Public Sub Seed(ByVal N As LongLong)
    mSeed = (N * 7919 + 13) And &H7FFFFFFF
    Rand 2: Rand 2
End Sub

Public Function Rand(ByVal N As Long) As Long
    mSeed = (mSeed * 1103515245 + 12345) And &H7FFFFFFF
    Rand = (mSeed \ 1024) Mod N
End Function

Public Function Pick(ParamArray A() As Variant) As Variant
    Pick = A(Rand(UBound(A) + 1))
End Function

Public Function RandText() As String
    Dim i As Long
    RandText = Pick("", "a", "b", "apple", "Apple", "banana", "[dir]", "[-c-]", "co-op", "coop", "zebra", "a b", "Ape", "1", "12", "x y z", "'q", "été", "ete", "Aal", "BA", "bb", "tab" & vbTab & "x", _
        "a long text that is wider than the box itself", "W", "é")
    If Rand(3) = 0 Then
        For i = 0 To Rand(6): RandText = RandText & Chr$(97 + Rand(4)): Next
    End If
End Function
