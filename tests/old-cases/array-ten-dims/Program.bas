Function Main() As Long
  Dim D(1, 1, 1, 1, 1, 1, 1, 1, 1, 1) As Byte
  D(1, 0, 1, 0, 1, 0, 1, 0, 1, 1) = 7
  Main = D(1, 0, 1, 0, 1, 0, 1, 0, 1, 1) + UBound(D, 10) + D(1, 1, 1, 1, 1, 1, 1, 1, 1, 1)
End Function
