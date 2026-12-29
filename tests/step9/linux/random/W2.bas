Attribute VB_Name = "W2"
Option Explicit
Option Console
#If Linux Then
Private Declare Sub PeekAt Lib "libc.so.6" Alias "memcpy" (ByVal a As LongPtr, ByVal b As LongPtr, ByVal n As LongPtr)
#Else
Private Declare Sub PeekAt Lib "kernel32" Alias "RtlMoveMemory" (ByVal a As LongPtr, ByVal b As LongPtr, ByVal n As LongPtr)
#End If
' The same random operations on windows, on Windows and on Linux: every message is written down.
Private Out As String
Private Wnds(0 To 9) As LongPtr
Private Seed As LongLong
Private Quiet As Boolean
Private Cls As String
Private Making As Long

Private Function Rand(ByVal n As Long) As Long
    Seed = (Seed * 1103515245 + 12345) And &H7FFFFFFF
    Rand = (Seed \ 65536) Mod n
End Function

Private Function NameOf(ByVal h As LongPtr) As String
    Dim i As Long
    If h = 0 Then NameOf = "-": Exit Function
    For i = 0 To 9
        If Wnds(i) = h Then NameOf = "w" & i: Exit Function
    Next
    NameOf = "?"
End Function

Private Function Proc(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Dim c As LongPtr, ps(0 To 8) As LongLong, i As Long, s As String, p As LongLong, id As Long
    If Msg = 129 Then Wnds(Making) = hWnd
    If Not Quiet Then
        s = NameOf(hWnd) & " "
        Select Case Msg
        Case 1: Say s & "CREATE"
        Case 2: Say s & "DESTROY"
        Case 130: Say s & "NCDESTROY"
        Case 129: Say s & "NCCREATE"
        Case 131: Say s & "NCCALCSIZE " & W
        Case 3: Say s & "MOVE " & Hex$(L)
        Case 5: Say s & "SIZE " & W & " " & Hex$(L)
        Case 7: Say s & "SETFOCUS " & NameOf(W)
        Case 8: Say s & "KILLFOCUS " & NameOf(W)
        Case 10: Say s & "ENABLE " & W
        Case 24: Say s & "SHOW " & W & " " & L
        Case 31: Say s & "CANCELMODE"
        Case 6: Say s & "ACTIVATE " & W & " " & NameOf(L)
        Case 134: Say s & "NCACTIVATE " & W
        Case 28: Say s & "ACTIVATEAPP " & W
        Case 533: Say s & "CAPTURECHANGED " & NameOf(L)
        Case 528: Say s & "PARENTNOTIFY " & Hex$(W) & " " & NameOf(L)
        Case 70, 71
            p = L
            Say s & IIf(Msg = 70, "CHANGING ", "CHANGED ") & IIf(Msg = 70, NameOf2(MemLL(p + 8)) & " ", "") & MemL(p + 16) & "," & MemL(p + 20) & "," & MemL(p + 24) & "," & MemL(p + 28) & " " & Hex$(MemL(p + 32))
        Case 15
            c = Win32.BeginPaint(hWnd, VarPtr(ps(0)))
            p = VarPtr(ps(0))
            Say s & "PAINT " & MemL(p + 12) & "," & MemL(p + 16) & "," & MemL(p + 20) & "," & MemL(p + 24) & " erase" & MemL(p + 8)
            Win32.EndPaint hWnd, VarPtr(ps(0))
            Exit Function
        Case 20: Proc = 1: Exit Function
        End Select
    ElseIf Msg = 15 Then
        c = Win32.BeginPaint(hWnd, VarPtr(ps(0)))
        Win32.EndPaint hWnd, VarPtr(ps(0))
        Exit Function
    ElseIf Msg = 20 Then
        Proc = 1: Exit Function
    End If
    Proc = Win32.DefWindowProcW(hWnd, Msg, W, L)
End Function

Private Function NameOf2(ByVal h As LongLong) As String
    If h >= -2 And h <= 1 Then NameOf2 = h Else NameOf2 = NameOf(h)
End Function

Private Function MemL(ByVal p As LongLong) As Long
    Dim m(0 To 1) As Long
    PeekAt VarPtr(m(0)), p, 4
    MemL = m(0)
End Function

Private Function MemLL(ByVal p As LongLong) As LongLong
    Dim m As LongLong
    PeekAt VarPtr(m), p, 8
    MemLL = m
End Function

Private Sub Say(ByVal s As String)
    Out = Out & s & vbLf
End Sub

Private Sub Pump()
    Dim m(0 To 5) As LongLong, n As Long
    Do While Win32.PeekMessageW(VarPtr(m(0)), 0, 0, 0, 1) <> 0
        Win32.DispatchMessageW VarPtr(m(0))
        n = n + 1
        If n > 200 Then Say "too many": Exit Do
    Loop
End Sub

Private Function Make(ByVal i As Long, ByVal Parent As Long, ByVal Style As Long, ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long) As LongPtr
    Dim s As String
    s = "n" & i
    Wnds(i) = 0
    Making = i
    Make = Win32.CreateWindowExW(0, StrPtr(Cls), StrPtr(s), Style, x, y, w, h, IIf(Parent < 0, 0, Wnds(IIf(Parent < 0, 0, Parent))), IIf(Parent < 0, 0, i), 0, 0)
    Wnds(i) = Make
End Function

Private Sub State()
    Dim i As Long, r(0 To 3) As Long, s As String, c(0 To 3) As Long
    For i = 0 To 7
        If Wnds(i) <> 0 Then
            Win32.GetWindowRect Wnds(i), VarPtr(r(0))
            Win32.GetClientRect Wnds(i), VarPtr(c(0))
            s = s & i & ":" & r(0) & "," & r(1) & "," & r(2) & "," & r(3) & "/" & c(2) & "," & c(3) & IIf(Win32.IsWindowVisible(Wnds(i)) <> 0, "v", "h") & " "
        End If
    Next
    Say "= " & s & NameOf(Win32.GetFocus()) & NameOf(Win32.GetActiveWindow()) & NameOf(Win32.GetCapture())
End Sub

Sub Main()
    Dim wc(0 To 9) As LongLong, i As Long, k As Long, f As Long, a As LongPtr, r(0 To 3) As Long, rounds As Long, first As Long, base As Long, lines As Long, s As String
    On Error GoTo bad
    Console.Show
    first = Val(Split(Command$, " ")(0))
    rounds = Val(Mid$(Command$, InStr(Command$ & " ", " ") + 1))
    base = Val(Mid$(Command$, InStrRev(Command$, " ") + 1))
#If Linux Then
#Else
    BenchStart "out/w2rep.txt"
#End If
    Cls = "T.W2"
    wc(0) = 80 + 8 * 4294967296^: wc(1) = AddressOf Proc: wc(8) = StrPtr(Cls)
    Win32.RegisterClassExW VarPtr(wc(0))
    For first = first To first + rounds - 1
        Seed = first * 7919
        Out = "": Quiet = False
        Say "round " & first
        k = IIf(first Mod 3 = 0, 0, &H2000000) Or &H4000000
        Quiet = True
        Make 9, -1, &H80000000, 0, 0, 50, 50
        Win32.ShowWindow Wnds(9), 5
        Pump
        Quiet = False
        Make 0, -1, &H80000000 Or k, 100, 100, 400, 300
        Make 1, 0, &H40000000 Or k Or IIf(Rand(2) = 0, 0, &H10000000), 10, 10, 200, 150
        Make 2, 0, &H50000000 Or k, 150, 40, 100, 80
        Make 3, 0, &H50800000 Or &H4000000, 220, 100, 100, 100
        Make 4, 1, &H54000000, 5, 5, 60, 60
        Make 5, 1, &H54800000, 40, 30, 90, 60
        Make 6, 5, &H54000000, 5, 5, 40, 30
        Make 7, -1, &H86000000, 300, 200, 200, 150
        Say "shown"
        Win32.ShowWindow Wnds(0), 5
        Pump
        State
        For i = 1 To 25
            k = Rand(8)
            If Wnds(k) <> 0 Then
                Select Case Rand(16)
                Case 0 To 4
                    f = Choose(Rand(6) + 1, 20, 21, 22, 16, 4, 0) Or IIf(Rand(8) = 0, 256, 0) Or IIf(Rand(8) = 0, 32, 0) Or IIf(Rand(10) = 0, 8, 0)
                    a = Choose(Rand(4) + 1, 0, 1, Wnds(Rand(8)), 0)
                    If a <> 0 And a <> 1 Then
                        If Win32.GetWindowLongPtrW(a, -8) <> Win32.GetWindowLongPtrW(Wnds(k), -8) Or a = Wnds(k) Then a = 1
                    End If
                    Dim x As Long, y As Long, w As Long, h As Long
                    x = Rand(300) - 30: y = Rand(200) - 30: w = Rand(250): h = Rand(200)
                    Say "> pos " & k & " after " & NameOf2(a) & " " & x & "," & y & "," & w & "," & h & " f" & Hex$(f)
                    Win32.SetWindowPos Wnds(k), a, x, y, w, h, f
                Case 5, 6
                    f = Choose(Rand(4) + 1, 0, 5, 8, 4)
                    If f = 0 And (k = 0 Or k = 7) Then f = 5
                    Say "> show " & k & " " & f
                    Win32.ShowWindow Wnds(k), f
                Case 7, 8
                    r(0) = Rand(200) - 20: r(1) = Rand(100) - 20: r(2) = r(0) + Rand(100): r(3) = r(1) + Rand(100)
                    Say "> invalidate " & k & " " & r(0) & "," & r(1) & "," & r(2) & "," & r(3)
                    Win32.InvalidateRect Wnds(k), IIf(Rand(3) = 0, 0, VarPtr(r(0))), Rand(2)
                Case 9
                    Say "> focus " & k
                    Say "gives " & NameOf(Win32.SetFocus(Wnds(k)))
                Case 10
                    f = Rand(2)
                    Say "> enable " & k & " " & f
                    Win32.EnableWindow Wnds(k), f
                Case 11
                    Say "> capture " & k
                    If Rand(2) = 0 Then Win32.ReleaseCapture Else Win32.SetCapture Wnds(k)
                Case 12
                    Say "> update " & k
                    Win32.UpdateWindow Wnds(k)
                Case 13
                    f = Rand(8)
                    If k > 0 And k < 7 And f < 7 And Wnds(f) <> 0 Then
                        Say "> parent " & k & " " & f
                        If f <> k Then If Win32.IsChild(Wnds(k), Wnds(f)) = 0 Then Win32.SetParent Wnds(k), Wnds(f)
                    End If
                Case 14
                    Say "> style " & k
                    Win32.SetWindowLongPtrW Wnds(k), -16, Win32.GetWindowLongPtrW(Wnds(k), -16) Xor &H800000
                    Win32.SetWindowPos Wnds(k), 0, 0, 0, 0, 0, 55
                Case 15
                    If Rand(3) = 0 And k > 0 Then
                        Say "> destroy " & k
                        Win32.DestroyWindow Wnds(k)
                    End If
                End Select
                If Rand(3) > 0 Then Pump
                State
                For f = 0 To 7
                    If Wnds(f) <> 0 Then If Win32.IsWindowEnabled(Wnds(f)) = 0 And Win32.GetWindowLongPtrW(Wnds(f), -16) = 0 Then Wnds(f) = 0
                Next
            End If
        Next
        Pump
        Quiet = True
        For i = 9 To 0 Step -1
            If Wnds(i) <> 0 Then a = Wnds(i): Win32.DestroyWindow a: Wnds(i) = 0
        Next
        Pump
        Console.WriteLine Out
    Next
    Exit Sub
bad:
    Console.WriteLine Out
    Console.WriteLine "ERROR " & Err.Description & " i" & i & " f" & f
End Sub
