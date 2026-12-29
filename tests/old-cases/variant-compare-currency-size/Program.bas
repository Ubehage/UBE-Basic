'A Variant holding text compared with a typed Currency (= and <), for the size of the comparison's library code.
Option Explicit

Sub Main()
  Dim V As Variant
  Dim X As Currency

  Console.Show
  V = "12"
  X = 12
  If (V = X) Then Console.WriteLine "same"
  If (X < V) Then Console.WriteLine "less"
End Sub
