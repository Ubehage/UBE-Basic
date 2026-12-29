Function Main() As Long
  ReDim X(5) As Long
  X(5) = 3
  If ((UBound(X) <> 5) Or (X(5) <> 3)) Then Main = 1
End Function
