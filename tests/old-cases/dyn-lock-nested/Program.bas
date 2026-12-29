Dim M() As Long
Dim E As Long

Sub Inner(X As Long)
  On Error Resume Next
  ReDim M(3)
  E = Err
End Sub

Sub Outer(X As Long)
  On Error Resume Next
  Inner M(2)
End Sub

Function Main() As Long
  On Error Resume Next
  ReDim M(100)
  Outer M(1)
  Err.Clear
  ReDim M(4)
  Main = (E * 100) + Err + UBound(M)
End Function