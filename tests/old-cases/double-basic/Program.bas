Option Explicit
Type Pair
  B As Byte
  D As Double
  F As Single
End Type
Dim ModD As Double
Dim ModF As Single
Function Milli(ByVal D As Double) As Long
  Milli = D * 1000
End Function
Function Giga(ByVal D As Double) As Long
  Giga = D * 1000000000
End Function
Sub Twice(ByRef V As Double)
  V = V * 2
End Sub
Function Half(ByVal V As Double) As Single
  Half = V / 2
End Function
Function Third() As Double
  Third = 1 / 3
End Function
Sub Main()
  Console.Show
  Dim D As Double, E As Double, F As Single, G As Single
  Dim L As Long, I As Integer, B As Byte, K As Boolean, T As String
  Dim A(1 To 3) As Double, DA() As Single, P As Pair
  D = 1.5
  Console.WriteLine "lit " & Milli(D) & " " & Milli(1E3) & " " & Milli(2#) & " " & Milli(1.5!) & " " & Milli(0.25) & " " & Milli(1.5E-2) & " " & Milli(1D2) & " " & Milli(12.5e+1)
  Console.WriteLine "div " & Milli(7 / 2) & " " & Milli(1 / 3) & " " & Milli(-7 / 2) & " " & Milli(1 / 8 / 2)
  Console.WriteLine "mix " & Milli(3 + D) & " " & Milli(D * 3) & " " & Milli(D - 0.25) & " " & Milli(-D) & " " & Milli(2 * 3 / 4) & " " & Milli(1 + 2 * 0.5)
  L = 2.5
  T = "round " & L
  L = 3.5
  T = T & " " & L
  L = -2.5
  T = T & " " & L
  L = -3.5
  T = T & " " & L
  L = 2.4999
  T = T & " " & L
  L = 2.5001
  T = T & " " & L
  B = 0.5
  T = T & " " & B
  I = 1.5
  T = T & " " & I
  D = 7.5
  I = D
  Console.WriteLine T & " " & I
  Console.WriteLine "intdiv " & (7.5 \ 2) & " " & (7.5 Mod 2) & " " & (6.5 \ 1) & " " & (6.5 Mod 4) & " " & (-7.5 \ 2) & " " & (7.4 Mod 2)
  F = 1.5
  G = 0.1
  Console.WriteLine "compare " & (0.1 + 0.2 = 0.3) & " " & (1.5 > 1) & " " & (F = 1.5) & " " & (G = 0.1) & " " & (2.5 = 5 / 2) & " " & (D < 8) & " " & (D <> 7.5)
  F = 1 / 3
  D = F
  L = 3
  I = 3
  Console.WriteLine "single " & Giga(D) & " " & Giga(F) & " " & Giga(F * 3 - 1) & " " & Giga(F * L - 1) & " " & Giga(F * I - 1) & " " & Giga(F + F - D - D)
  F = 16777217
  L = F
  Console.WriteLine "single big " & L
  D = 0.4
  If D Then Console.WriteLine "if 0.4 True" Else Console.WriteLine "if 0.4 False"
  D = 0
  If D Then Console.WriteLine "if 0 True" Else Console.WriteLine "if 0 False"
  D = 0.4
  K = D
  T = "bool " & K
  D = True
  T = T & " " & Milli(D)
  K = False
  D = K
  Console.WriteLine T & " " & Milli(D)
  Console.WriteLine "len " & Len(D) & " " & Len(F) & " " & Len(P)
  D = 1.25
  Twice D
  Console.WriteLine "byref " & Milli(D)
  L = 3
  Console.WriteLine "byval " & Milli(Half(L)) & " " & Milli(Half(2.5)) & " " & Giga(Third())
  A(2) = 0.5
  A(3) = A(2) * 3
  Console.WriteLine "array " & Milli(A(1)) & " " & Milli(A(2)) & " " & Milli(A(3))
  ReDim DA(0 To 2)
  DA(1) = 0.75
  DA(2) = DA(1) + A(3)
  Console.WriteLine "dynamic " & Milli(DA(1)) & " " & Milli(DA(2))
  P.D = 2.75
  P.F = P.D / 2
  P.B = P.F
  Console.WriteLine "member " & Milli(P.D) & " " & Milli(P.F) & " " & P.B
  ModD = 0.125
  ModF = ModD * 8
  Console.WriteLine "module " & Milli(ModD) & " " & Milli(ModF)
  D = 1E+308
  E = 4.94065645841247E-324
  Console.WriteLine "extremes " & (D > 1E+307) & " " & (E > 0) & " " & (E / 2 = 0)
  D = 123456789.123456
  L = D
  Console.WriteLine "large " & L & " " & Milli(D - L)
End Sub
