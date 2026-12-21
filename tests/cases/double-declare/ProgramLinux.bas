' Linux's version (Linux has no msvcrt, ucrtbase or oleaut32): the same C functions from libm.so.6, Singles and
' Doubles ByVal in the floating-point registers (as on Windows x64), mixed with whole numbers (ldexp), ByRef (modf,
' frexp). Linux has no VarR8Round (Double in, Long out, a Double ByRef): libm's lrint (a Double in, a whole number
' out, a C long: LongLong; rounds half to even, as VarR8Round does) and sincos (a Double in, two Doubles ByRef out) stand in for it.
Declare Function Sqrt Lib "libm.so.6" Alias "sqrt" (ByVal D As Double) As Double
Declare Function Pow Lib "libm.so.6" Alias "pow" (ByVal X As Double, ByVal Y As Double) As Double
Declare Function LdExp Lib "libm.so.6" Alias "ldexp" (ByVal X As Double, ByVal E As Long) As Double
Declare Function ModF Lib "libm.so.6" Alias "modf" (ByVal X As Double, ByRef Whole As Double) As Double
Declare Function FrExp Lib "libm.so.6" Alias "frexp" (ByVal X As Double, ByRef E As Long) As Double
Declare Function SqrtF Lib "libm.so.6" Alias "sqrtf" (ByVal X As Single) As Single
Declare Function Atan2F Lib "libm.so.6" Alias "atan2f" (ByVal Y As Single, ByVal X As Single) As Single
Declare Function Fma Lib "libm.so.6" Alias "fma" (ByVal A As Double, ByVal B As Double, ByVal C As Double) As Double
Declare Function LRint Lib "libm.so.6" Alias "lrint" (ByVal Value As Double) As LongLong
Declare Sub SinCos Lib "libm.so.6" Alias "sincos" (ByVal X As Double, ByRef Sine As Double, ByRef Cosine As Double)
Sub Main()
  Console.Show
  Dim W As Double, E As Long, L As Long, D As Double, F As Single, C As Double
  Console.WriteLine "sqrt " & Sqrt(2) & " " & Sqrt(16&)
  Console.WriteLine "pow " & Pow(2, 0.5) & " " & Pow(2, 10)
  Console.WriteLine "ldexp " & LdExp(1.5, 4)
  Console.WriteLine "modf " & ModF(3.75, W) & " " & W
  Console.WriteLine "frexp " & FrExp(10, E) & " " & E
  F = 2
  Console.WriteLine "sqrtf " & SqrtF(F) & " " & SqrtF(2)
  D = SqrtF(2)
  Console.WriteLine "sqrtf as Double " & D
  Console.WriteLine "atan2f " & Atan2F(1, 1)
  Console.WriteLine "fma " & Fma(0.1, 10, -1)
  L = 16
  Console.WriteLine "Long to Double " & Sqrt(L)
  Console.WriteLine "lrint " & LRint(1.5) & " " & LRint(2.5) & " " & LRint(-2.5) & " " & LRint(1.25)
  SinCos 1, W, C
  Console.WriteLine "sincos " & W & " " & C
End Sub
