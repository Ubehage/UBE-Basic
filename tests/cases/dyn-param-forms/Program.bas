Sub Touch(A() As Long)
  On Error Resume Next
  A(2) = 7
End Sub

Function Upper(A() As Long) As Long
  On Error Resume Next
  Upper = UBound(A)
End Function

Function Main() As Long
  Dim A() As Long
  Dim R As Long
  ReDim A(3)
  Touch A()
  Call Touch(A)
  R = A(2)
  R = (R * 10) + Upper(A())
  Erase A
  R = (R * 10) + Upper(A)
  R = (R * 100) + Err
  Main = R
End Function