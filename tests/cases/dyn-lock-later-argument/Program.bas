Dim M() As Long

Function Shrink() As Long
  ReDim M(1)
  Shrink = 9
End Function

Sub Two(X As Long, ByVal Y As Long)
  X = X + Y
End Sub

Function Main() As Long
  On Error Resume Next
  ReDim M(100)
  M(1) = 1
  Two M(1), Shrink()
  Main = (((Err * 1000) + UBound(M)) * 100) + M(1)
End Function