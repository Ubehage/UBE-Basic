Private Type Item
  Name As String
  Values() As Long
End Type

Function Main() As Long
  Dim A() As Item
  Dim B() As Item
  Dim R As Item
  ReDim A(1 To 2)
  R.Name = "two"
  ReDim R.Values(0 To 1)
  R.Values(1) = 9
  A(2) = R
  B = A
  R.Name = "changed"
  R.Values(1) = 1
  A(2) = R
  If (B(2).Name <> "two") Or (A(2).Name <> "changed") Or (B(1).Name <> "") Then Exit Function
  R = B(2)
  If (R.Values(1) <> 9) Or (UBound(R.Values) <> 1) Then Exit Function
  B = A
  R = B(2)
  If (B(2).Name <> "changed") Or (R.Values(1) <> 1) Then Exit Function
  Main = 1
End Function
