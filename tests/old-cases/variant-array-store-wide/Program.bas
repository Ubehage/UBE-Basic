Option Explicit

Sub Main()
  Dim V As Variant
  Dim L(1) As LongLong
  Dim H(1) As Long128
  Dim P(1) As LongPtr

  Console.Show
  V = L
  Console.WriteLine "1 " & VarType(V) & " " & TypeName(V)
  V = H
  Console.WriteLine "2 " & VarType(V) & " " & TypeName(V)
  V = P
  Console.WriteLine "3 " & VarType(V) & " " & TypeName(V)
End Sub
