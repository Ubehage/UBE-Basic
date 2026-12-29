Attribute VB_Name = "T2"
Option Explicit
' T2 seed count op depth srcdepth options
Private mSeed As LongLong
Private mLine As String
Private Sub Out(ByVal S As String)
    Console.WriteLine mLine & S
    mLine = ""
End Sub
Private Function R(ByVal N As Long) As Long
    mSeed = (mSeed * 1103515245 + 12345) And 2147483647
    R = (mSeed \ 65536) Mod N
End Function
Private Function Col() As Long
    Select Case R(6)
    Case 0: Col = 0
    Case 1: Col = &HFFFFFF
    Case 2: Col = 255
    Case Else: Col = R(256) + R(256) * 256& + R(256) * 65536
    End Select
End Function
Private Function Rop3() As Long
    Dim c As Long
    c = R(256)
    If R(3) = 0 Then c = 204
    Rop3 = c * 65536
End Function
Private Sub Save(ByVal Name As String, ByVal Bits As LongLong, ByVal W0 As Long, ByVal H0 As Long)
    Dim b() As Byte, f As Integer, i As Long
    ReDim b(0 To 53 + W0 * H0 * 4)
    b(0) = 66: b(1) = 77: b(10) = 54: b(14) = 40: b(18) = W0: b(22) = H0: b(26) = 1: b(28) = 32
    For i = 0 To W0 * H0 * 4 - 1: b(54 + i) = Peek(Bits + i): Next
    f = FreeFile
    Open Name For Output As #f: Close #f
    Open Name For Binary As #f: Put #f, , b: Close #f
End Sub
Private Function Peek(ByVal A As LongLong) As Byte
    Dim b As Byte
    W.CopyMemory VarPtr(b), A, 1
    Peek = b
End Function
Sub Main()
    Dim a() As String, first As Long, count As Long, op As Long, depth As Long, sdepth As Long, opts As String, k As Long, i As Long, n As Long, j As Long
    Dim s(0 To 31) As Long, v(0 To 39) As Long, v2(0 To 39) As Long, tb(0 To 255) As Long, mono(0 To 59) As Long, p() As Long, w0 As Long, h0 As Long, size As Long, shown As Long
    Dim o As Long, r1 As Long, r2 As Long, compared As Long, failed As Long, worst As Long, x() As Long, y() As Long, diff As Long, ts(0 To 30) As Long, fs(0 To 30) As Long, wide As Long, mostfar As Long
    Dim sum As LongLong
    Console.Show
    a = Split(Command & "      ", " ")
    first = Val(a(0)): count = Val(a(1)): op = Val(a(2)): depth = Val(a(3)): sdepth = Val(a(4)): opts = a(5)
    If depth = 0 Then depth = 32
    If sdepth = 0 Then sdepth = 32
    w0 = 96: h0 = 72
    size = w0 * 4
    If depth < 32 Then size = ((w0 * depth + 31) \ 32) * 4
    size = size * h0 \ 4
    ReDim p(0 To size - 1), x(0 To size - 1), y(0 To size - 1)
    For k = first To first + count - 1
        mSeed = k * 7919 + 17: R 2: R 2
        For i = 0 To 255: tb(i) = R(256) + R(256) * 256& + R(256) * 65536: Next
        If sdepth = 1 Or depth = 1 Then tb(0) = 0: tb(1) = &HFFFFFF
        For i = 0 To 59: mono(i) = R(32768) * 65536 + R(65536): Next
        s(0) = 13: If InStr(opts, "r") > 0 Then s(0) = 1 + R(16)
        s(1) = 1 + R(2): s(2) = Col(): s(3) = Col()
        s(4) = 1 + R(3): If InStr(opts, "c") > 0 Then s(4) = 3
        s(5) = 1 + R(2)
        s(6) = 0: If InStr(opts, "v") > 0 Then s(6) = R(3)
        s(7) = R(40) - 20: s(8) = R(40) - 20: s(9) = 1 + R(20): s(10) = 1 + R(20): s(11) = 1 + R(20): s(12) = 1 + R(20)
        If R(3) = 0 Then s(11) = -s(11): s(7) = 90
        If R(3) = 0 Then s(12) = -s(12): s(8) = 70
        If InStr(opts, "e") > 0 Then s(10) = s(9): s(12) = Sgn(s(12)) * Abs(s(11))
        If InStr(opts, "+") > 0 Then s(11) = Abs(s(11)): s(12) = Abs(s(12)): s(7) = 0: s(8) = 0
        s(13) = R(20) - 8: s(14) = R(20) - 8
        s(15) = 0: s(16) = R(2): s(17) = Col()
        If InStr(opts, "d") > 0 Then s(15) = R(5)
        If InStr(opts, "n") > 0 Then s(15) = 5
        If InStr(opts, "w") > 0 Then s(16) = 2 + R(15)
        If InStr(opts, "6") > 0 Then s(15) = 6
        s(18) = R(5): s(19) = Col(): s(20) = R(6)
        If InStr(opts, "h") > 0 Then s(18) = 4
        If InStr(opts, "s") > 0 Then s(18) = 0
        s(21) = 0: If InStr(opts, "i") > 0 Then s(21) = R(3)
        For i = 22 To 29: s(i) = R(90): Next
        s(30) = 1 + R(4): s(31) = Col()
        OW.Setup s, w0, h0, depth, sdepth, tb, VarPtr(mono(0)): OG.Setup s, w0, h0, depth, sdepth, tb, VarPtr(mono(0))
        For i = 0 To size - 1: p(i) = R(65536) * 65536# - 2147483648#: p(i) = p(i) Or R(65536): Next
        If InStr(opts, "0") > 0 Then For i = 0 To size - 1: p(i) = &HFFFFFFFF: Next
        W.CopyMemory OW.Bits, VarPtr(p(0)), size * 4: W.CopyMemory OG.Bits, VarPtr(p(0)), size * 4
        n = 40 * 30: If sdepth < 32 Then n = ((40 * sdepth + 31) \ 32) * 30
        For i = 0 To n - 1: p(i) = R(65536) * 65536# - 2147483648#: p(i) = p(i) Or R(65536): Next
        If InStr(opts, "p") > 0 Then For i = 0 To n - 1: p(i) = p(i) And &H7F7F7F Or &H80000000: Next
        W.CopyMemory OW.SrcBits, VarPtr(p(0)), n * 4: W.CopyMemory OG.SrcBits, VarPtr(p(0)), n * 4
        For j = 1 To 5
            o = op: If op = 0 Then o = 1 + R(24)
            For i = 0 To 19: v(i) = R(120) - 12: Next
            If R(3) = 0 Then v(2) = v(0) + R(12): v(3) = v(1) + R(12)
            If (o = 1 Or o = 2 Or o = 9) And R(3) = 0 Then For i = 2 To 19: v(i) = v(i - 2) + R(13) - 6: Next
            v(20) = R(7): v(21) = R(30): v(22) = R(30)
            v(23) = R(16): v(24) = R(16)
            If R(2) = 0 Then v(24) = v(24) Or 4096
            If R(2) = 0 Then v(24) = v(24) Or 2048
            If R(2) = 0 Then v(24) = v(24) Or 8192
            If R(6) = 0 Then v(24) = v(24) Or 16384
            If R(6) = 0 Then v(24) = v(24) Or 32768
            v(25) = R(50) - 8: v(26) = R(40) - 8: v(27) = R(20) - 5: v(28) = R(20) - 5
            v(29) = R(16): v(29) = ((v(29) And 12) * 20 + (v(29) And 3) * 5) * 65536
            v(30) = Rop3(): v(31) = R(50) - 8: v(32) = R(40) - 8
            v(33) = R(12): v(34) = R(10): v(35) = 1 + R(28): v(36) = 1 + R(20): v(37) = R(256) * 65536: If R(2) = 0 And sdepth = 32 Then v(37) = v(37) Or &H1000000
            If R(2) = 0 Then v(37) = v(37) Or &HFF0000
            If R(2) = 0 Then v(35) = Abs(v(25)): v(36) = Abs(v(26))
            v(38) = Col()
            For i = 0 To 39: v2(i) = v(i): Next
            r1 = OW.Act(o, v): r2 = OG.Act(o, v2)
            W.CopyMemory VarPtr(x(0)), OW.Bits, size * 4: W.CopyMemory VarPtr(y(0)), OG.Bits, size * 4
            diff = 0
            For i = 0 To size - 1
                If depth = 32 Then
                    If (x(i) And &HFFFFFF) <> (y(i) And &HFFFFFF) Then diff = diff + 1
                ElseIf x(i) <> y(i) Then
                    diff = diff + 1
                End If
            Next
            ts(o) = ts(o) + 1
            If diff > 0 Or r1 <> r2 Then
                fs(o) = fs(o) + 1
                If diff > worst Then worst = diff
                sum = sum + diff
                If shown < Val(a(6) & "") Or shown < 4 And a(6) = "" Then
                    shown = shown + 1
                    Out "seed " & k & " step " & j & " op " & o & " diff " & diff & " result " & r1 & " " & r2
                    mLine = mLine & "  s:": For i = 0 To 31: mLine = mLine & " " & s(i): Next: Out ""
                    mLine = mLine & "  v:": For i = 0 To 38: mLine = mLine & " " & v2(i): Next: Out ""
                    n = 0
                    For i = 0 To size - 1
                        If x(i) <> y(i) And n < 6 And depth = 32 Then n = n + 1: mLine = mLine & "  (" & (i Mod w0) & "," & (h0 - 1 - i \ w0) & ") " & Hex$(x(i)) & "/" & Hex$(y(i))
                    Next
                    Out ""
                    If shown = 1 And depth = 32 Then Save "w.bmp", OW.Bits, w0, h0: Save "g.bmp", OG.Bits, w0, h0
                End If
                W.CopyMemory OG.Bits, OW.Bits, size * 4
            End If
        Next
        OW.Done: OG.Done
    Next
    For i = 1 To 24
        If ts(i) > 0 Then mLine = mLine & i & ": " & fs(i) & "/" & ts(i) & "  "
    Next
    Out " failed/compared; most pixels " & worst & " all " & sum
End Sub
