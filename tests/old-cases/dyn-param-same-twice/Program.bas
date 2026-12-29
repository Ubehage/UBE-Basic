Function Twice(A() As Long, B() As Long) As Long
  ReDim A(0 To 1)
  Twice = UBound(B)
End Function

Function Main() As Long
  Dim A() As Long
  ReDim A(7)
  Main = (Twice(A, A) * 10) + UBound(A)
End Function