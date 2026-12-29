Declare Function Sqrt Lib "msvcrt" Alias "sqrt" (ByVal D As Double) As Double
Declare Function Pow Lib "msvcrt" Alias "pow" (ByVal X As Double, ByVal Y As Double) As Double
Declare Function LdExp Lib "msvcrt" Alias "ldexp" (ByVal X As Double, ByVal E As Long) As Double
Declare Function ModF Lib "msvcrt" Alias "modf" (ByVal X As Double, ByRef Whole As Double) As Double
Declare Function FrExp Lib "msvcrt" Alias "frexp" (ByVal X As Double, ByRef E As Long) As Double
Declare Function SqrtF Lib "msvcrt" Alias "sqrtf" (ByVal X As Single) As Single
Declare Function Atan2F Lib "msvcrt" Alias "atan2f" (ByVal Y As Single, ByVal X As Single) As Single
Declare Function Fma Lib "ucrtbase" Alias "fma" (ByVal A As Double, ByVal B As Double, ByVal C As Double) As Double
Declare Function VarR8Round Lib "oleaut32" (ByVal Value As Double, ByVal Places As Long, ByRef Result As Double) As Long
Sub Main()
  Console.Show
  Dim W As Double, E As Long, L As Long, D As Double, F As Single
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
  Console.WriteLine "VarR8Round " & VarR8Round(1.25, 1, W) & " " & W & " " & VarR8Round(1.35, 1, W) & " " & W
End Sub
