' Len of a Variant (0.0.96): the length of its value as text, as in VB6 (Empty 0, 12345 five, 1.5 three).
Option Explicit
Sub Main()
  Console.Show
  Dim V
  Dim A(1) As Variant
  Console.WriteLine Len(V)
  V = 12345
  Console.WriteLine Len(V)
  A(1) = 1.5
  Console.WriteLine Len(A(1))
  V = "four"
  Console.WriteLine Len(V) + Len(A(1))
End Sub
