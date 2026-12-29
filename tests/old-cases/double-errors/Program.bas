Option Explicit
Function Milli(ByVal D As Double) As Long
  On Error Resume Next
  Milli = D * 1000
End Function
Sub Main()
  On Error Resume Next
  Console.Show
  Dim D As Double, F As Single, L As Long, I As Integer, B As Byte, Z As Double
  D = 5
  Z = 0
  Err.Clear
  D = 1 / Z
  Console.WriteLine "1/0 " & Err & " " & Milli(D)
  Err.Clear
  D = 0 / Z
  Console.WriteLine "0/0 " & Err & " " & Milli(D)
  Err.Clear
  D = Z / Z
  Console.WriteLine "z/z " & Err & " " & Milli(D)
  Z = -1
  Err.Clear
  D = Z / 0
  Console.WriteLine "-1/0 " & Err & " " & Milli(D)
  Err.Clear
  D = 1E+308 * 10
  Console.WriteLine "big* " & Err & " " & Milli(D)
  Z = 1E+308
  Err.Clear
  D = Z * 10
  Console.WriteLine "big* var " & Err & " " & Milli(D)
  Err.Clear
  D = Z + Z
  Console.WriteLine "big+ " & Err & " " & Milli(D)
  Err.Clear
  D = -Z - Z
  Console.WriteLine "big- " & Err & " " & Milli(D)
  Z = 1E-310
  Err.Clear
  D = 1 / Z
  Console.WriteLine "big/ " & Err & " " & Milli(D)
  F = 5
  D = 1E+39
  Err.Clear
  F = D
  Console.WriteLine "single over " & Err & " " & Milli(F)
  D = 1E-46
  Err.Clear
  F = D
  Console.WriteLine "single under " & Err & " " & Milli(F)
  F = 3E+38
  Err.Clear
  F = F * 10
  Console.WriteLine "single* " & Err & " " & Milli(F / 1E+35)
  L = 5
  D = 2147483647.5
  Err.Clear
  L = D
  Console.WriteLine "long over " & Err & " " & L
  D = 2147483646.5
  Err.Clear
  L = D
  Console.WriteLine "long near " & Err & " " & L
  I = 5
  D = 32767.5
  Err.Clear
  I = D
  Console.WriteLine "int over " & Err & " " & I
  B = 5
  D = -0.5
  Err.Clear
  B = D
  Console.WriteLine "byte -0.5 " & Err & " " & B
  B = 5
  D = -0.6
  Err.Clear
  B = D
  Console.WriteLine "byte -0.6 " & Err & " " & B
  L = 5
  D = 1E+20
  Err.Clear
  L = D \ 1
  Console.WriteLine "intdiv big " & Err & " " & L
  Z = 0
  Err.Clear
  L = 7.5 \ Z
  Console.WriteLine "intdiv 0 " & Err & " " & L
  Z = 0.4
  Err.Clear
  L = 7 \ Z
  Console.WriteLine "intdiv 0.4 " & Err & " " & L
  Err.Clear
  L = 7 Mod Z
  Console.WriteLine "mod 0.4 " & Err & " " & L
  L = 2147483647
  D = 5
  Err.Clear
  D = L * L
  Console.WriteLine "whole " & Err & " " & (D > 4.6E+18)
  Err.Clear
  D = 5
  Err.Clear
  D = L * L * L
  Console.WriteLine "whole too big " & Err & " " & Milli(D)
  Err.Clear
  L = Milli(1E+300)
  Console.WriteLine "argument " & Err & " " & L
  Console.WriteLine "after " & Err
End Sub
