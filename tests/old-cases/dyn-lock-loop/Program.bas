Dim M() As Long

Sub Two(X As Long, ByVal Y As Long)
  X = X + Y
End Sub

Function Main() As Long
  Dim I As Long
  Dim R As Long
  ReDim M(10)
  For I = 1 To 1000000
    Two M(1), 1
  Next I
  R = M(1)
  ReDim M(2)
  Main = R + Err + UBound(M)
End Function