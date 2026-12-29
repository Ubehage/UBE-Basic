Dim M() As Long

Sub Raiser(X As Long)
  Err.Raise 5
End Sub

Function Main() As Long
  On Error Resume Next
  Dim R As Long
  ReDim M(100)
  Raiser M(1)
  R = Err
  Err.Clear
  ReDim M(4)
  Main = (R * 100) + Err + UBound(M)
End Function