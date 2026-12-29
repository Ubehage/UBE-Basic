Type TT
  V() As Long
  F(1 To 3) As Long
End Type

Dim R As TT

Sub Fill(A() As Long)
  ReDim A(1 To 4)
  A(4) = 44
End Sub

Sub Twice(A() As Long)
  A(2) = A(2) * 2
End Sub

Function Main() As Long
  Dim T As TT
  Fill T.V
  R.F(2) = 3
  Twice R.F
  Fill R.V
  Twice R.V
  Main = T.V(4) + UBound(T.V) + R.F(2) + R.V(4)
End Function
