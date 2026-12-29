Attribute VB_Name = "MathText"
Option Explicit
' (the types and helpers that this test needs to see the bits of a Double)
Private Type Halves
  L As Long
  H As Long
End Type
Private Type Whole
  D As Double
End Type
Sub P(ByVal Label As String, ByVal D As Double)
  Console.WriteLine Label & "|" & CStr(D) & "|"
End Sub
Sub E(ByVal Label As String)
  Console.WriteLine Label & "|err " & Err.Number
  Err.Clear
End Sub
Sub Main(): Console.Show
  Dim D As Double, F As Single, X As Double
  On Error Resume Next
  P "Sqr 2", Sqr(2): P "Sqr 0", Sqr(0): P "Sqr 1E-310", Sqr(1E-310): P "Sqr 1E308", Sqr(1E+308)
  X = -9: X = Sqr(-1): E "Sqr -1 " & X
  P "Exp 1", Exp(1): P "Exp 0.5", Exp(0.5): P "Exp -1", Exp(-1): P "Exp 709", Exp(709): P "Exp -745", Exp(-745): P "Exp -746", Exp(-746): P "Exp 20", Exp(20)
  X = -9: X = Exp(710): E "Exp 710 " & X
  P "Log 2", Log(2): P "Log 10", Log(10): P "Log 0.5", Log(0.5): P "Log 1E308", Log(1E+308): P "Log 1E-310", Log(1E-310): P "Log 1", Log(1)
  X = -9: X = Log(0): E "Log 0 " & X
  X = -9: X = Log(-1): E "Log -1 " & X
  P "Sin 1", Sin(1): P "Sin 0.5", Sin(0.5): P "Sin 3.14159265358979", Sin(3.14159265358979): P "Sin 100", Sin(100): P "Sin 1E10", Sin(1E+10)
  P "Sin 1E18", Sin(1E+18): P "Sin 1E19", Sin(1E+19): P "Sin 1E300", Sin(1E+300): P "Sin -2", Sin(-2)
  P "Cos 1", Cos(1): P "Cos 0", Cos(0): P "Cos 100", Cos(100): P "Cos 1E19", Cos(1E+19)
  P "Tan 1", Tan(1): P "Tan 1.5707963267949", Tan(1.5707963267949): P "Tan 100", Tan(100): P "Tan 1E19", Tan(1E+19)
  P "Atn 1", Atn(1): P "Atn 1*4", Atn(1) * 4: P "Atn 0.5", Atn(0.5): P "Atn 1E300", Atn(1E+300): P "Atn -3", Atn(-3)
  P "2^0.5", 2 ^ 0.5: P "2^10", 2 ^ 10: P "-2^3", (-2) ^ 3: P "-2^-3", (-2) ^ -3: P "10^-2", 10 ^ -2: P "2^-1074", 2 ^ -1074
  P "0^0", 0 ^ 0: P "1.5^2.5", 1.5 ^ 2.5: P "3^40", 3 ^ 40: P "7^0.1", 7 ^ 0.1: P "-8^(1/3) neg?", 0
  X = -9: X = (-8) ^ (1 / 3): E "-8^(1/3) " & X
  X = -9: X = 0 ^ -1: E "0^-1 " & X
  X = -9: X = 2 ^ 1024: E "2^1024 " & X
  X = -9: X = 10 ^ 400: E "10^400 " & X
  P "2^3^2", 2 ^ 3 ^ 2: P "-2^2", -2 ^ 2: P "2^-2^-1", 2 ^ -2
  F = 2: P "F^0.5", F ^ 0.5: P "Sqr F", Sqr(F): P "Sin F", Sin(F)
  P "4^0.5", 4 ^ 0.5: P "1E308^2?", 0
  P "Exp(Log(10))", Exp(Log(10))
End Sub
Function HalfOf(ByVal D As Double, ByVal High As Boolean) As Long
  Dim P As Halves, Q As Whole
  Q.D = D
  LSet P = Q
  If High Then HalfOf = P.H Else HalfOf = P.L
End Function
Function HexOf(ByVal V As Long) As String
  Dim I As Long, N As Long
  For I = 1 To 8
    N = V And 15
    HexOf = Mid$("0123456789ABCDEF", N + 1, 1) & HexOf
    V = (V And &HFFFFFFF0) \ 16 And &HFFFFFFF
  Next
End Function
