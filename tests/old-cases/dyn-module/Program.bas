Private M() As Long

Sub Fill()
  ReDim M(1 To 4)
  M(4) = 40
End Sub

Function Main() As Long
  Fill
  Main = M(4) + UBound(M)
End Function
