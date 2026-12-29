Function Fresh() As Long
  Dim A(100000) As Long
  A(1) = A(1) + 1
  Fresh = A(1)
End Function
Function Main() As Long
  Main = Fresh() + Fresh() * 10
End Function
