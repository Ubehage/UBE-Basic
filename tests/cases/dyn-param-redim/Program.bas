Sub Grow(A() As Long)
  On Error Resume Next
  ReDim A(1 To 6)
  A(6) = 66
End Sub

Sub Clear(A() As Long)
  On Error Resume Next
  Erase A
End Sub

Function Main() As Long
  On Error Resume Next
  Dim A() As Long
  Dim R As Long
  Grow A
  R = (LBound(A) * 1000) + (UBound(A) * 100) + A(6)
  Clear A
  R = (R * 100) + UBound(A)
  R = (R * 100) + Err
  Main = R
End Function