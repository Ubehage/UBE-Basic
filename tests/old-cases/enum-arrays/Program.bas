Enum E
  A = 3
  B
End Enum

Sub Main()
  Console.Show
  Dim F(A) As E
  Dim V() As E
  ReDim V(2)
  V(1) = A + 4
  F(A) = B
  Console.WriteLine V(1) & " " & LBound(V) & " " & UBound(V) & " " & UBound(F) & " " & F(3)
  ReDim V(B) As E
  Console.WriteLine UBound(V)
End Sub
