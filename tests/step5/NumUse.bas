Attribute VB_Name = "NumUse"
Option Explicit
' Abs, Sgn, Int, Fix, Round and Sqr where UBE goes beyond VB6 or differs from it (vb6-lang/11-numbers.md):
' prints only what is wrong, then how many checks were made.
Private Checks As Long, Failed As Long
Private Trace As String

Private Sub Ck(ByVal What As String, ByVal Got As String, ByVal Want As String)
    Checks = Checks + 1
    If Got <> Want Then Failed = Failed + 1: Console.WriteLine What & ": " & Got & " instead of " & Want
End Sub

Private Function E() As String
    If Err.Number <> 0 Then E = " e" & Err.Number
    Err.Clear
End Function

Private Function N(ByVal Name As String, ByVal V As Double) As Double
    Trace = Trace & Name
    N = V
End Function

Sub Main(): Console.Show
    Dim l As LongLong, x As Double, f As Single, c As Currency, p As Long, i As Integer
    On Error Resume Next
    ' Round with decimals, as on paper (owner, 2026-12-26)
    Ck "Round 0.125", Round(0.125, 2) & " " & Round(-0.125, 2) & " " & Round(2.675, 2) & " " & Round(1.005, 2), "0.13 -0.13 2.68 1.01"
    Ck "Round halves", Round(2.5) & " " & Round(3.5) & " " & Round(-2.5) & " " & Round(2.5, 0), "2 4 -2 2"
    p = 1: Ck "Round 0.25", Round(0.25, p) & " " & Round(0.35, p) & " " & Round(9.95, p) & " " & Round(99.95, p), "0.3 0.4 10 100"
    f = 2.675: Ck "Round Single", Round(f, 2) & " " & Round(f) & " " & Round(f, 9), "2.68 3 2.675"
    c = 1.125: Ck "Round Currency", Round(c, 2) & " " & Round(-c, 2) & " " & Round(c, 3) & " " & Round(c, 7) & " " & Round(c) & " " & Round(2.5@), "1.13 -1.13 1.125 1.125 1 2"
    c = 7: c = Round(922337203685477.5807@): Ck "Round Currency too large", c & E(), "7 e6"
    c = 7: c = Round(922337203685477.5807@, 3): Ck "Round Currency too large", c & E(), "7 e6"
    Ck "Round small", Round(0.0004, 3) & " " & Round(0.0005, 3) & " " & Round(1E-20, 5) & " " & Round(123456.789, 20), "0 0.001 0 123456.789"
    Ck "Round 1/3", (Round(1 / 3, 20) = 1 / 3) & " " & Round(1 / 3, 4), "True 0.3333"
    Ck "Round names", Round(NumDigitsAfterDecimal:=N("a", 1), Number:=N("b", 0.25)) & Trace, "0.3ab"
    Trace = "": Ck "Round order", Round(N("a", 0.25), N("b", 1)) & Trace, "0.3ab"
    Ck "Round text", Round("2.345", "2"), "2.35"
    ' LongLong
    l = -9223372036854775807: Ck "Abs LongLong", Abs(l) & " " & Sgn(l) & " " & Int(l) & " " & Fix(l) & " " & Round(l, 2), "9223372036854775807 -1 -9223372036854775807 -9223372036854775807 -9223372036854775807"
    l = l - 1: p = 7: l = Abs(l): Ck "Abs smallest", l & E(), "-9223372036854775808 e6"
    i = -32768: Ck "Abs i + 0", Abs(i + 0), "32768"
    c = -922337203685477.5807@ - 0.0001@: c = Abs(c): Ck "Abs smallest Currency", c & E(), "-922337203685477.5808 e6"
    c = -922337203685477.5@: c = Int(c): Ck "Int Currency", c & E(), "-922337203685477.5 e6"
    ' the sign of zero, and numbers without a fraction
    x = Fix(-0.5): Ck "Fix -0.5", x, "0"
    x = Int(-1E+300): Ck "Int -1E300", x, "-1E+300"
    Ck "Sqr", Sqr(2) & " " & (Sqr(2) * Sqr(2) = 2) & " " & Sqr(144@) & " " & Sqr(l + 1 And 255), "1.4142135623731 False 12 1"
    x = 7: x = Sqr(-0.0001@): Ck "Sqr below 0", x & E(), "7 e5"
    ' in an expression and as an index
    Dim a(0 To 3) As Long
    a(Int(2.9)) = 5: a(Abs(-3)) = 6
    Ck "index", a(2) & a(3), "56"
    If Sgn(-2.5) = -1 And Math.Abs(-1.5) = 1.5 And Conversion.Int(1.5) = 1 Then Ck "names", "ok", "ok" Else Ck "names", "no", "ok"
    Console.WriteLine Checks & " checks, " & Failed & " failed"
End Sub
