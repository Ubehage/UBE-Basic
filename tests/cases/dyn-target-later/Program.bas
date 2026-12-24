Dim M() As Long

Function Shrink() As Long
  On Error Resume Next
  ReDim M(1)
  Shrink = 9
End Function

Function Index() As Long
  On Error Resume Next
  ReDim M(1 To 3)
  Index = 2
End Function

Function Main() As Long
  On Error Resume Next
  Dim R As Long
  ReDim M(100)
  M(50) = Shrink()
  R = (Err * 10) + UBound(M)
  Err.Clear
  ReDim M(100)
  M(Index()) = 5
  R = (((R * 10) + Err) * 10) + UBound(M)
  R = (R * 10) + M(2)
  ReDim M(100)
  M(1) = Shrink()
  R = (((R * 10) + Err) * 10) + UBound(M)
  R = (R * 10) + M(1)
  Main = R
End Function