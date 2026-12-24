Option Explicit
Const A = 0.1
Const B = A + 0.2
Const C = 1 / 3
Const P = 2 ^ 10
Const L As Long = 2.5
Const L2 As Long = 3.5
Const S As Single = 0.1
Const SD As Double = S
Const F! = 0.5
Const H# = 1
Const N = -0.5
Const T = 1 / 3 * 3
Const Q = 0.1 * 3
Const W = 7 \ 2.5
Const M = 7.5 Mod 2
Const Mixed = 1 + 0.5
Const IntDiv = 7 / 2
Const Big = 1E+300
Const Cmp = (0.1 + 0.2 = 0.3)
Const Neg = -A
Const SS As Single = 1 / 3
Const Tiny = 4.94065645841247E-324
Const DD = 0.1 + 0.2 - 0.3
Private Function Bits(ByVal D As Double) As String
  On Error Resume Next
  Bits = Hex$(PeekLong(VarPtr(D) + 4)) & ":" & Hex$(PeekLong(VarPtr(D)))
End Function
Sub Main()
  On Error Resume Next
  Console.Show
  Console.WriteLine "A " & A & " " & Bits(A)
  Console.WriteLine "B " & B & " " & Bits(B) & " =0.3 " & (B = 0.3)
  Console.WriteLine "C " & C & " " & Bits(C)
  Console.WriteLine "P " & P
  Console.WriteLine "L " & L & " L2 " & L2
  Console.WriteLine "S " & S & " =0.1 " & (S = 0.1) & " " & Bits(S)
  Console.WriteLine "SD " & SD & " " & Bits(SD)
  Console.WriteLine "F " & F & " H " & H
  Console.WriteLine "N " & N
  Console.WriteLine "T " & T & " " & Bits(T)
  Console.WriteLine "Q " & Q & " " & Bits(Q)
  Console.WriteLine "W " & W & " M " & M
  Console.WriteLine "Mixed " & Mixed & " IntDiv " & IntDiv
  Console.WriteLine "Big " & Big & " Cmp " & Cmp & " Neg " & Neg
  Console.WriteLine "SS " & SS
  Console.WriteLine "Tiny " & Tiny & " " & Bits(Tiny)
  Console.WriteLine "DD " & DD & " " & Bits(DD)
  Dim X As Double
  X = 0.1: X = X + 0.2
  Console.WriteLine "run-time 0.1+0.2 " & Bits(X)
  X = 1E+308: X = X * 10 / 10
  Console.WriteLine "run-time R " & X
End Sub
