Type TT
  V() As Long
End Type

Dim A() As TT

Sub Init(T As TT)
  ReDim T.V(1 To 2)
End Sub

Sub Resize(T As TT)
  ReDim Preserve T.V(1 To 9)
End Sub

Function Grow() As Long
  ReDim Preserve A(1 To 5)
  Grow = 6
End Function

Function GrowInner() As Long
  Resize A(1)
  GrowInner = 7
End Function

Function Shrink() As Long
  ReDim Preserve A(1 To 1)
  Shrink = 8
End Function

Function Main() As Long
  Dim R As Long
  On Error Resume Next
  ReDim A(1 To 2)
  Init A(1)
  A(1).V(2) = Grow()
  R = A(1).V(2) + UBound(A)
  A(1).V(2) = GrowInner()
  R = (R * 100) + A(1).V(2) + UBound(A(1).V)
  Init A(2)
  A(2).V(1) = Shrink()
  R = (R * 10) + Err.Number
  Main = R
End Function
