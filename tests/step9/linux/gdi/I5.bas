Attribute VB_Name = "I5"
Option Explicit
' icons that are PNG files, and the hot spots of cursors
Private mB() As Byte, mN As Long
Private Sub Put1(ByVal v As Long): mB(mN) = v And 255: mN = mN + 1: End Sub
Private Sub Big4(ByVal v As Long)
    Put1 (v And &HFF000000) \ 16777216 And 255: Put1 v \ 65536 And 255: Put1 v \ 256 And 255: Put1 v And 255
End Sub
Private Sub Chunk(ByVal Name4 As String, D() As Byte, ByVal n As Long)
    Dim i As Long, k As Long, c As LongLong, from As Long
    Big4 n: from = mN
    For i = 1 To 4: Put1 Asc(Mid$(Name4, i, 1)): Next
    For i = 0 To n - 1: Put1 D(i): Next
    c = 4294967295^
    For i = from To mN - 1
        c = c Xor mB(i)
        For k = 1 To 8: If (c And 1) <> 0 Then c = (c \ 2) Xor 3988292384^ Else c = c \ 2
        Next
    Next
    c = c Xor 4294967295^
    Put1 c \ 16777216: Put1 (c \ 65536) And 255: Put1 (c \ 256) And 255: Put1 c And 255
End Sub
Sub Main()
    Dim t(0 To 255) As Long, a(0 To 1) As LongLong, p(0 To 1) As LongLong, d As LongLong, o As LongLong, s As Long, w0 As Long, h0 As Long, i As Long, x As Long, y As Long
    Dim b() As Byte, n As Long, l As Long, s1 As Long, s2 As Long, ic As LongLong, ig As LongLong, g(0 To 9215) As Long, h(0 To 9215) As Long, bad As Long, sig As Variant, ii(0 To 9) As Long, hx As Long, hy As Long, cx As Long, badspot As Long, null0 As Long
    Console.Show
    OW.MakeDib a(0), d, p(0), o, 96, 96, 32, t: OG.MakeDib a(1), d, p(1), o, 96, 96, 32, t
    For s = 1 To 200
        Rnd -1: Randomize s
        w0 = 1 + Int(Rnd * 64): h0 = 1 + Int(Rnd * 64)
        ReDim mB(0 To 70000): mN = 0
        For Each sig In Array(137, 80, 78, 71, 13, 10, 26, 10): Put1 sig: Next
        ReDim b(0 To 40000)
        b(3) = w0: b(7) = h0: b(8) = 8: b(9) = 6: Chunk "IHDR", b, 13
        l = (w0 * 4 + 1) * h0: b(0) = &H78: b(1) = 1: b(2) = 1: b(3) = l And 255: b(4) = l \ 256: b(5) = 255 - b(3): b(6) = 255 - b(4)
        n = 7: s1 = 1: s2 = 0
        For y = 1 To h0: For x = 0 To w0 * 4
            If x = 0 Then b(n) = 0 Else b(n) = Int(Rnd * 256)
            If x > 0 And x Mod 4 = 0 Then If Rnd < 0.5 Then b(n) = IIf(Rnd < 0.5, 0, 255)
            s1 = (s1 + b(n)) Mod 65521: s2 = (s2 + s1) Mod 65521: n = n + 1
        Next: Next
        b(n) = s2 \ 256: b(n + 1) = s2 And 255: b(n + 2) = s1 \ 256: b(n + 3) = s1 And 255
        Chunk "IDAT", b, n + 4: Chunk "IEND", b, 0
        ic = W.CreateIconFromResourceEx(VarPtr(mB(0)), mN, 1, &H30000, 0, 0, 0): ig = Gdi.CreateIconFromResourceEx(VarPtr(mB(0)), mN, 1, &H30000, 0, 0, 0)
        If ic = 0 Then null0 = null0 + 1
        For i = 0 To 9215: g(i) = Int(Rnd * 16777216): Next
        W.CopyMemory p(0), VarPtr(g(0)), 36864: W.CopyMemory p(1), VarPtr(g(0)), 36864
        W.DrawIconEx a(0), 5, 5, ic, 0, 0, 0, 0, 3: Gdi.DrawIconEx a(1), 5, 5, ig, 0, 0, 0, 0, 3
        W.GdiFlush
        W.CopyMemory VarPtr(g(0)), p(0), 36864: W.CopyMemory VarPtr(h(0)), p(1), 36864
        For i = 0 To 9215: If ((g(i) Xor h(i)) And &HFFFFFF) <> 0 Then bad = bad + 1: Exit For
        Next
        W.DestroyIcon ic: Gdi.DestroyIcon ig
        ' a cursor of 32 bits in another size
        ReDim b(0 To 10000)
        b(4) = 40: b(8) = 32: b(12) = 64: b(16) = 1: b(18) = 1
        b(0) = Int(Rnd * 32): b(2) = Int(Rnd * 32): cx = Int(Rnd * 70)
        ic = W.CreateIconFromResourceEx(VarPtr(b(0)), 9000, 0, &H30000, cx, cx, 0): ig = Gdi.CreateIconFromResourceEx(VarPtr(b(0)), 9000, 0, &H30000, cx, cx, 0)
        W.GetIconInfo ic, VarPtr(ii(0)): Gdi.IconSpot ig, 0, hx, hy
        If ii(1) <> hx Or ii(2) <> hy Then badspot = badspot + 1: If badspot < 9 Then Console.WriteLine b(0) & "," & b(2) & " size " & cx & ": " & ii(1) & "," & ii(2) & " mine " & hx & "," & hy
    Next
    W.CopyMemory p(1), VarPtr(g(0)), 0: Gdi.DrawIconEx a(1), 60, 60, Gdi.LoadIconW(0, 32512), 0, 0, 0, 0, 3: Save "g.bmp", p(1), 96, 96
    Console.WriteLine "png bad " & bad & " of 200 (no icon: " & null0 & "), spots bad " & badspot
End Sub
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
