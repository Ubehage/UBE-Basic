Dim M() As Long
Dim U As Long

Sub NoLock(X As Long)
  ReDim Preserve M(10)
  U = UBound(M)
End Sub

Function Main() As Long
  Dim P As LongPtr
  ReDim M(100)
  P = VarPtr(M(1))
  ReDim M(5)
  NoLock (M(1))
  Main = (UBound(M) * 100) + Err + U - 5
End Function