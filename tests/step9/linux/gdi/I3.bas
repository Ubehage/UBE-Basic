Attribute VB_Name = "I3"
Option Explicit
' random icons through both: I3 seed count resize(0 1) shown [neg]
Private Function R(ByVal n As Long) As Long
    R = Int(Rnd * n)
End Function
Sub Main()
    Dim t(0 To 255) As Long, a(0 To 1) As LongLong, d As LongLong, p(0 To 1) As LongLong, o As LongLong, c() As String, seed As Long, i As Long, k As Long, b() As Byte
    Dim iw As Long, ih As Long, bits As Long, sort As Long, st As Long, ms As Long, n As Long, q(0 To 9) As Long, f As Long, cx As Long, cy As Long, x As Long, y As Long, dw As Long, dh As Long
    Dim ic As LongLong, ig As LongLong, g(0 To 9215) As Long, h(0 To 9215) As Long, bad(0 To 9) As Long, runs(0 To 9) As Long, most(0 To 9) As Long, u As Long, diff As Long, m As Long, shown As Long, rw As Long, rg As Long, z As Long
    Console.Show
    c = Split(Command, " ")
    OW.MakeDib a(0), d, p(0), o, 96, 96, 32, t
    OG.MakeDib a(1), d, p(1), o, 96, 96, 32, t
    For seed = Val(c(0)) To Val(c(0)) + Val(c(1)) - 1
        Rnd -1: Randomize seed
        If R(2) = 0 Then iw = Choose(R(3) + 1, 16, 32, 48): ih = iw Else iw = 1 + R(64): ih = 1 + R(64)
        sort = R(6): bits = Choose(sort + 1, 1, 4, 8, 24, 32, 32)
        st = ((iw * bits + 31) \ 32) * 4: ms = ((iw + 31) \ 32) * 4: n = 0: If bits <= 8 Then n = 2 ^ bits
        ReDim b(0 To 40 + n * 4 + (st + ms) * ih - 1)
        For i = 40 To UBound(b): b(i) = R(256): Next
        If sort = 4 Then For i = 43 To 40 + st * ih - 1 Step 4: b(i) = 0: Next
        If sort = 5 Then For i = 43 To 40 + st * ih - 1 Step 4: k = R(3): If k < 2 Then b(i) = k * 255
        Next
        If sort = 0 Then For i = 0 To 3: b(40 + i) = 0: b(44 + i) = 255: Next
        q(0) = 40: q(1) = iw: q(2) = ih * 2: q(3) = 1 + bits * 65536: q(8) = 0
        W.CopyMemory VarPtr(b(0)), VarPtr(q(0)), 40
        cx = 0: cy = 0
        If c(2) = "1" Then cx = 1 + R(70): cy = 1 + R(70)
        If c(2) = "2" Then cx = iw + R(3) - 1: cy = ih + R(3) - 1
        ic = W.CreateIconFromResourceEx(VarPtr(b(0)), UBound(b) + 1, 1, &H30000, cx, cy, 0)
        ig = Gdi.CreateIconFromResourceEx(VarPtr(b(0)), UBound(b) + 1, 1, &H30000, cx, cy, 0)
        For i = 0 To 9215: g(i) = R(16777216): Next
        W.CopyMemory p(0), VarPtr(g(0)), 36864: W.CopyMemory p(1), VarPtr(g(0)), 36864
        f = 3: If R(5) = 0 Then f = 1 + R(2)
        x = R(60) - 10: y = R(60) - 10: dw = 0: dh = 0
        If R(2) = 0 Then dw = R(80): dh = R(80)
        If UBound(c) >= 4 Then If R(2) = 0 Then dw = -dw
        If UBound(c) >= 4 Then If R(2) = 0 Then dh = -dh
        z = 0: If R(5) = 0 Then z = 1
        rw = W.DrawIconEx(a(0), x, y, ic, dw, dh, 0, IIf(z = 0, 0, W.GetSysColorBrush(15)), f): rg = Gdi.DrawIconEx(a(1), x, y, ig, dw, dh, 0, IIf(z = 0, 0, Gdi.GetSysColorBrush(15)), f)
        W.GdiFlush
        W.CopyMemory VarPtr(g(0)), p(0), 36864: W.CopyMemory VarPtr(h(0)), p(1), 36864
        diff = 0: m = 0
        For i = 0 To 9215
            If ((g(i) Xor h(i)) And &HFFFFFF) <> 0 Then
                diff = diff + 1
                For k = 0 To 2
                    u = Abs(((g(i) \ 256 ^ k) And 255) - ((h(i) \ 256 ^ k) And 255)): If u > m Then m = u
                Next
            End If
        Next
        runs(sort) = runs(sort) + 1
        If diff > 0 Or rw <> rg Then
            bad(sort) = bad(sort) + 1: If m > most(sort) Then most(sort) = m
            If shown < Val(c(3)) Then shown = shown + 1: Console.WriteLine "seed " & seed & " " & iw & "x" & ih & " bits " & bits & " sort " & sort & " to " & cx & "x" & cy & " drawn " & x & "," & y & " " & dw & "x" & dh & " flags " & f & " z " & z & " diff " & diff & " most " & m & " ret " & rw & rg
        End If
        W.DestroyIcon ic: Gdi.DestroyIcon ig
    Next
    For i = 0 To 5: Console.WriteLine i & ": " & bad(i) & "/" & runs(i) & " most " & most(i): Next
End Sub
