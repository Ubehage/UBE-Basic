Option Explicit
Option Base 1

Sub Main()
  Dim V As Variant
  Console.Show
  V = Array(1, 2)
  Console.WriteLine "1 " & LBound(V) & " " & UBound(V)
  V = OtherArray()
  Console.WriteLine "2 " & LBound(V) & " " & UBound(V)
  V = Array()
  Console.WriteLine "4 " & LBound(V) & " " & UBound(V)
End Sub
