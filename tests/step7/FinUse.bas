Attribute VB_Name = "FinUse"
' The financial functions (vb6-lang/11-numbers.md): results, checks and errors, then random cases with the bits of the results.
' vb6-lang/measure/m127-financial runs the same in VB6.
Option Explicit
#If Linux Then
Private Declare Sub CopyMemory Lib "libc.so.6" Alias "memcpy" (Dest As Any, Src As Any, ByVal n As LongPtr)
#ElseIf UBE Then
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Dest As Any, Src As Any, ByVal n As LongPtr)
#Else
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Dest As Any, Src As Any, ByVal n As Long)
#End If
Private vals() As Double, one() As Double, two() As Double, none() As Double, gain() As Double, late() As Double
Private Seed As Long

Private Function Bits(ByVal d As Double) As String
    Dim a(1) As Long
    CopyMemory a(0), d, 8
    Bits = Right$("0000000" & Hex$(a(1)), 8) & Right$("0000000" & Hex$(a(0)), 8)
End Function

' The next whole number from 0 to Limit - 1.
Private Function Pick(ByVal Limit As Long) As Long
    Seed = (Seed * 1021& + 25673&) Mod 1048576
    Pick = Seed Mod Limit
End Function

Private Sub Show2(ByVal Name As String, ByVal V As Variant)
    If Err.Number <> 0 Then Note Name & "error " & Err.Number Else Note Name & Bits(CDbl(V))
    Err.Clear
End Sub

Private Function Arg(ByVal d As Double) As String
    Arg = Trim$(Str$(d)) & "|"
End Function

Private Sub Cases()
    Dim i As Long, r As Double, n As Double, p As Double, f As Double, m As Double, due As Integer, per As Double, s As String
    Dim v() As Double, k As Long, c As Double, X As Variant
    On Error Resume Next
    For i = 1 To 400
        Select Case Pick(4)
        Case 0: r = (Pick(1000) + 1) / 1000000
        Case 1: r = (Pick(100) + 1) / 1000
        Case 2: r = (Pick(100) + 1) / 100
        Case 3: r = -(Pick(400) + 1) / 1000
        End Select
        n = Pick(480) + 1
        If Pick(4) = 0 Then n = n + 0.25
        If r > 0.3 Then n = (Pick(60) + 1)
        p = Pick(1000000) / 100
        f = Pick(1000000) / 100
        If Pick(2) = 0 Then f = 0
        m = -(Pick(100000) + 1) / 100
        due = Pick(2)
        per = Pick(Int(n)) + 1
        s = Arg(r) & Arg(n) & Arg(p) & Arg(f) & Arg(due)
        Err.Clear: X = Empty: X = Pmt(r, n, p, f, due): Show2 "Pmt|" & s, X
        Err.Clear: X = Empty: X = IPmt(r, per, n, p, f, due): Show2 "IPmt|" & s & Arg(per), X
        Err.Clear: X = Empty: X = PPmt(r, per, n, p, f, due): Show2 "PPmt|" & s & Arg(per), X
        s = Arg(r) & Arg(n) & Arg(m) & Arg(f) & Arg(due)
        Err.Clear: X = Empty: X = PV(r, n, m, f, due): Show2 "PV|" & s, X
        Err.Clear: X = Empty: X = FV(r, n, m, f, due): Show2 "FV|" & s, X
        s = Arg(r) & Arg(m) & Arg(p) & Arg(f) & Arg(due)
        Err.Clear: X = Empty: X = NPer(r, m, p, f, due): Show2 "NPer|" & s, X
        s = Arg(n) & Arg(m) & Arg(p) & Arg(f) & Arg(due)
        If n < 100 Then Err.Clear: X = Empty: X = Rate(n, m, p, f, due): Show2 "Rate|" & s, X
        c = p + 5
        Err.Clear: X = Empty: X = DDB(c, f / 10, n, per): Show2 "DDB|" & Arg(c) & Arg(f / 10) & Arg(n) & Arg(per) & Arg(2), X
        k = Pick(20) + 2
        ReDim v(1 To k)
        v(1) = -c * 10
        s = Arg(r) & Arg(v(1))
        For k = 2 To UBound(v)
            v(k) = Pick(500000) / 100
            s = s & Arg(v(k))
        Next
        Err.Clear: X = Empty: X = NPV(r, v): Show2 "NPV|" & s, X
        Err.Clear: X = Empty: X = IRR(v): Show2 "IRR|" & s, X
        Err.Clear: X = Empty: X = MIRR(v, r, 0.05): Show2 "MIRR|" & s, X
    Next
End Sub

Private Sub Part1()
    Dim X As Variant
    On Error Resume Next
    Err.Clear: X = Empty: X = SLN(10000, 1000, 7): R "SLN(10000, 1000, 7)", X
    Err.Clear: X = Empty: X = SLN(10000, 1000, 0): R "SLN(10000, 1000, 0)", X
    Err.Clear: X = Empty: X = SLN(10000, 1000, -5): R "SLN(10000, 1000, -5)", X
    Err.Clear: X = Empty: X = SYD(10000, 1000, 7, 3): R "SYD(10000, 1000, 7, 3)", X
    Err.Clear: X = Empty: X = SYD(10000, 1000, 7, 0): R "SYD(10000, 1000, 7, 0)", X
    Err.Clear: X = Empty: X = SYD(10000, 1000, 7, 7.5): R "SYD(10000, 1000, 7, 7.5)", X
    Err.Clear: X = Empty: X = SYD(10000, 1000, 7, 0.5): R "SYD(10000, 1000, 7, 0.5)", X
    Err.Clear: X = Empty: X = SYD(10000, -1, 7, 3): R "SYD(10000, -1, 7, 3)", X
    Err.Clear: X = Empty: X = SYD(1000, 10000, 7, 3): R "SYD(1000, 10000, 7, 3)", X
    Err.Clear: X = Empty: X = DDB(10000, 1000, 7, 3): R "DDB(10000, 1000, 7, 3)", X
    Err.Clear: X = Empty: X = DDB(10000, 1000, 7, 7): R "DDB(10000, 1000, 7, 7)", X
    Err.Clear: X = Empty: X = DDB(10000, 1000, 7, 2.5, 1.5): R "DDB(10000, 1000, 7, 2.5, 1.5)", X
    Err.Clear: X = Empty: X = DDB(10000, 1000, 7, 1): R "DDB(10000, 1000, 7, 1)", X
    Err.Clear: X = Empty: X = DDB(10000, 9500, 7, 1): R "DDB(10000, 9500, 7, 1)", X
    Err.Clear: X = Empty: X = DDB(10000, 9500, 7, 2): R "DDB(10000, 9500, 7, 2)", X
    Err.Clear: X = Empty: X = DDB(10000, 1000, 1.5, 1): R "DDB(10000, 1000, 1.5, 1)", X
    Err.Clear: X = Empty: X = DDB(10000, 1000, 2, 1): R "DDB(10000, 1000, 2, 1)", X
    Err.Clear: X = Empty: X = DDB(10000, 1000, 2, 2): R "DDB(10000, 1000, 2, 2)", X
    Err.Clear: X = Empty: X = DDB(10000, 1000, 7, 3, 0): R "DDB(10000, 1000, 7, 3, 0)", X
    Err.Clear: X = Empty: X = DDB(10000, 1000, 7, 0): R "DDB(10000, 1000, 7, 0)", X
    Err.Clear: X = Empty: X = DDB(10000, 1000, 7, 8): R "DDB(10000, 1000, 7, 8)", X
    Err.Clear: X = Empty: X = DDB(10000, -1, 7, 3): R "DDB(10000, -1, 7, 3)", X
    Err.Clear: X = Empty: X = DDB(0, 0, 7, 3): R "DDB(0, 0, 7, 3)", X
    Err.Clear: X = Empty: X = DDB(-5, 0, 7, 3): R "DDB(-5, 0, 7, 3)", X
    Err.Clear: X = Empty: X = DDB(1000, 2000, 7, 3): R "DDB(1000, 2000, 7, 3)", X
    Err.Clear: X = Empty: X = DDB(10000, 0, 5, 3, 8): R "DDB(10000, 0, 5, 3, 8)", X
    Err.Clear: X = Empty: X = DDB(10000, 0, 5, 2.5, 8): R "DDB(10000, 0, 5, 2.5, 8)", X
    Err.Clear: X = Empty: X = Pmt(0.005, 360, 200000): R "Pmt(0.005, 360, 200000)", X
    Err.Clear: X = Empty: X = Pmt(0.005, 0, 200000): R "Pmt(0.005, 0, 200000)", X
    Err.Clear: X = Empty: X = Pmt(0, 10, 200000): R "Pmt(0, 10, 200000)", X
    Err.Clear: X = Empty: X = Pmt(0, 10, 200000, 5, 1): R "Pmt(0, 10, 200000, 5, 1)", X
    Err.Clear: X = Empty: X = Pmt(0.005, 360, 200000, 1000, 1): R "Pmt(0.005, 360, 200000, 1000, 1)", X
    Err.Clear: X = Empty: X = Pmt(0.005, 360, 200000, 1000, 7): R "Pmt(0.005, 360, 200000, 1000, 7)", X
    Err.Clear: X = Empty: X = Pmt(0.005, -10, 1000): R "Pmt(0.005, -10, 1000)", X
    Err.Clear: X = Empty: X = Pmt(-0.01, 10, 1000): R "Pmt(-0.01, 10, 1000)", X
    Err.Clear: X = Empty: X = Pmt(-1, 10, 1000): R "Pmt(-1, 10, 1000)", X
    Err.Clear: X = Empty: X = Pmt(-2, 3, 1000): R "Pmt(-2, 3, 1000)", X
    Err.Clear: X = Empty: X = Pmt(-2, 2.5, 1000): R "Pmt(-2, 2.5, 1000)", X
    Err.Clear: X = Empty: X = Pmt(0.1, 10, Null): R "Pmt(0.1, 10, Null)", X
    Err.Clear: X = Empty: X = Pmt(0.1, 10, 1000, , 1): R "Pmt(0.1, 10, 1000, , 1)", X
End Sub

Private Sub Part2()
    Dim X As Variant
    On Error Resume Next
    Err.Clear: X = Empty: X = Pmt(1, 2000, 1000): R "Pmt(1, 2000, 1000)", X
    Err.Clear: X = Empty: X = PV(0, 10, 100): R "PV(0, 10, 100)", X
    Err.Clear: X = Empty: X = PV(0, 10, 100, 50, 1): R "PV(0, 10, 100, 50, 1)", X
    Err.Clear: X = Empty: X = PV(0.1, 0, 100): R "PV(0.1, 0, 100)", X
    Err.Clear: X = Empty: X = FV(0, 10, 100): R "FV(0, 10, 100)", X
    Err.Clear: X = Empty: X = FV(0, 10, 100, 50, 1): R "FV(0, 10, 100, 50, 1)", X
    Err.Clear: X = Empty: X = FV(0.1, 0, 100, 5): R "FV(0.1, 0, 100, 5)", X
    Err.Clear: X = Empty: X = FV(-1, 10, 100): R "FV(-1, 10, 100)", X
    Err.Clear: X = Empty: X = FV(-0.5, 10, 100): R "FV(-0.5, 10, 100)", X
    Err.Clear: X = Empty: X = IPmt(0.005, 0, 360, 200000): R "IPmt(0.005, 0, 360, 200000)", X
    Err.Clear: X = Empty: X = IPmt(0.005, 1, 360, 200000): R "IPmt(0.005, 1, 360, 200000)", X
    Err.Clear: X = Empty: X = IPmt(0.005, 1, 360, 200000, 0, 1): R "IPmt(0.005, 1, 360, 200000, 0, 1)", X
    Err.Clear: X = Empty: X = IPmt(0.005, 2, 360, 200000, 0, 1): R "IPmt(0.005, 2, 360, 200000, 0, 1)", X
    Err.Clear: X = Empty: X = IPmt(0.005, 360, 360, 200000): R "IPmt(0.005, 360, 360, 200000)", X
    Err.Clear: X = Empty: X = IPmt(0.005, 360.5, 360, 200000): R "IPmt(0.005, 360.5, 360, 200000)", X
    Err.Clear: X = Empty: X = IPmt(0.005, 361, 360, 200000): R "IPmt(0.005, 361, 360, 200000)", X
    Err.Clear: X = Empty: X = IPmt(0, 3, 10, 1000): R "IPmt(0, 3, 10, 1000)", X
    Err.Clear: X = Empty: X = PPmt(0.005, 0, 360, 200000): R "PPmt(0.005, 0, 360, 200000)", X
    Err.Clear: X = Empty: X = PPmt(0.005, 1, 360, 200000): R "PPmt(0.005, 1, 360, 200000)", X
    Err.Clear: X = Empty: X = PPmt(0.005, 1, 360, 200000, 0, 1): R "PPmt(0.005, 1, 360, 200000, 0, 1)", X
    Err.Clear: X = Empty: X = PPmt(0.005, 361, 360, 200000): R "PPmt(0.005, 361, 360, 200000)", X
    Err.Clear: X = Empty: X = PPmt(0, 3, 10, 1000): R "PPmt(0, 3, 10, 1000)", X
    Err.Clear: X = Empty: X = NPer(0, 100, -1000): R "NPer(0, 100, -1000)", X
    Err.Clear: X = Empty: X = NPer(0, 0, -1000): R "NPer(0, 0, -1000)", X
    Err.Clear: X = Empty: X = NPer(0, 100, 0, 1000): R "NPer(0, 100, 0, 1000)", X
    Err.Clear: X = Empty: X = NPer(-1, 100, -1000): R "NPer(-1, 100, -1000)", X
    Err.Clear: X = Empty: X = NPer(-0.5, -100, 1000): R "NPer(-0.5, -100, 1000)", X
    Err.Clear: X = Empty: X = NPer(0.1, -100, 1000): R "NPer(0.1, -100, 1000)", X
    Err.Clear: X = Empty: X = NPer(0.1, -101, 1000): R "NPer(0.1, -101, 1000)", X
    Err.Clear: X = Empty: X = NPer(0.1, 100, 1000): R "NPer(0.1, 100, 1000)", X
    Err.Clear: X = Empty: X = NPer(0.1, -100, 0, 0): R "NPer(0.1, -100, 0, 0)", X
    Err.Clear: X = Empty: X = NPer(0.1, -200, 1000, 0, 1): R "NPer(0.1, -200, 1000, 0, 1)", X
    Err.Clear: X = Empty: X = Rate(0, -100, 1000): R "Rate(0, -100, 1000)", X
    Err.Clear: X = Empty: X = Rate(-1, -100, 1000): R "Rate(-1, -100, 1000)", X
    Err.Clear: X = Empty: X = Rate(12, -100, 1000): R "Rate(12, -100, 1000)", X
    Err.Clear: X = Empty: X = Rate(12, -100, 1000, 0, 0, 0.5): R "Rate(12, -100, 1000, 0, 0, 0.5)", X
    Err.Clear: X = Empty: X = Rate(12, -100, 1000, 0, 0, 10): R "Rate(12, -100, 1000, 0, 0, 10)", X
    Err.Clear: X = Empty: X = Rate(12, -100, 1000, 0, 0, 30): R "Rate(12, -100, 1000, 0, 0, 30)", X
    Err.Clear: X = Empty: X = Rate(12, -100, 1200): R "Rate(12, -100, 1200)", X
    Err.Clear: X = Empty: X = Rate(12, 100, 1000): R "Rate(12, 100, 1000)", X
End Sub

Private Sub Part3()
    Dim X As Variant
    On Error Resume Next
    Err.Clear: X = Empty: X = Rate(12, -100, 1000, 0, 0, 0): R "Rate(12, -100, 1000, 0, 0, 0)", X
    Err.Clear: X = Empty: X = Rate(12, -100, 1000, 0, 0, -1): R "Rate(12, -100, 1000, 0, 0, -1)", X
    Err.Clear: X = Empty: X = Rate(12, -100, 1000, 0, 0, -0.5): R "Rate(12, -100, 1000, 0, 0, -0.5)", X
    Err.Clear: X = Empty: X = Rate(360, -1199.1, 200000): R "Rate(360, -1199.1, 200000)", X
    Err.Clear: X = Empty: X = Rate(48, -300, 10000, 0, 1): R "Rate(48, -300, 10000, 0, 1)", X
    Err.Clear: X = Empty: X = Rate(10, 0, -1000, 2000): R "Rate(10, 0, -1000, 2000)", X
    Err.Clear: X = Empty: X = NPV(0.1, vals): R "NPV(0.1, vals)", X
    Err.Clear: X = Empty: X = NPV(-1, vals): R "NPV(-1, vals)", X
    Err.Clear: X = Empty: X = NPV(0, vals): R "NPV(0, vals)", X
    Err.Clear: X = Empty: X = NPV(-0.5, vals): R "NPV(-0.5, vals)", X
    Err.Clear: X = Empty: X = NPV(0.1, one): R "NPV(0.1, one)", X
    Err.Clear: X = Empty: X = NPV(0.1, two): R "NPV(0.1, two)", X
    Err.Clear: X = Empty: X = NPV(0.1, none): R "NPV(0.1, none)", X
    Err.Clear: X = Empty: X = IRR(vals): R "IRR(vals)", X
    Err.Clear: X = Empty: X = IRR(vals, 0.5): R "IRR(vals, 0.5)", X
    Err.Clear: X = Empty: X = IRR(vals, 1): R "IRR(vals, 1)", X
    Err.Clear: X = Empty: X = IRR(vals, 10): R "IRR(vals, 10)", X
    Err.Clear: X = Empty: X = IRR(vals, -0.5): R "IRR(vals, -0.5)", X
    Err.Clear: X = Empty: X = IRR(vals, -0.9): R "IRR(vals, -0.9)", X
    Err.Clear: X = Empty: X = IRR(vals, -1): R "IRR(vals, -1)", X
    Err.Clear: X = Empty: X = IRR(vals, -0.999995): R "IRR(vals, -0.999995)", X
    Err.Clear: X = Empty: X = IRR(one): R "IRR(one)", X
    Err.Clear: X = Empty: X = IRR(two): R "IRR(two)", X
    Err.Clear: X = Empty: X = IRR(none): R "IRR(none)", X
    Err.Clear: X = Empty: X = IRR(gain): R "IRR(gain)", X
    Err.Clear: X = Empty: X = IRR(late): R "IRR(late)", X
    Err.Clear: X = Empty: X = MIRR(vals, 0.1, 0.12): R "MIRR(vals, 0.1, 0.12)", X
    Err.Clear: X = Empty: X = MIRR(vals, -1, 0.12): R "MIRR(vals, -1, 0.12)", X
    Err.Clear: X = Empty: X = MIRR(vals, 0.1, -1): R "MIRR(vals, 0.1, -1)", X
    Err.Clear: X = Empty: X = MIRR(gain, 0.1, 0.12): R "MIRR(gain, 0.1, 0.12)", X
    Err.Clear: X = Empty: X = MIRR(late, 0.1, 0.12): R "MIRR(late, 0.1, 0.12)", X
    Err.Clear: X = Empty: X = MIRR(one, 0.1, 0.12): R "MIRR(one, 0.1, 0.12)", X
    Err.Clear: X = Empty: X = MIRR(none, 0.1, 0.12): R "MIRR(none, 0.1, 0.12)", X
    Err.Clear: X = Empty: X = TypeName(Pmt(0.1, 10, 100)): R "TypeName(Pmt(0.1, 10, 100))", X
End Sub

Sub Main()
    OpenReport
    ReDim vals(4): vals(0) = -70000: vals(1) = 12000: vals(2) = 15000: vals(3) = 18000: vals(4) = 21000
    ReDim one(3 To 3): one(3) = 5
    ReDim two(1, 1)
    ReDim gain(2): gain(0) = 5: gain(1) = 6: gain(2) = 7
    ReDim late(1 To 4): late(1) = 100: late(2) = 200: late(3) = -50: late(4) = -400
    Part1
    Part2
    Part3
    Seed = 4711
    Cases
    CloseReport
End Sub
