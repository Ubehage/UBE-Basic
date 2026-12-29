Type Pair
  A As Long
End Type

Private Function Pairs() As Pair()
  Dim T() As Pair
  ReDim T(0 To 1)
  Pairs = T
End Function

Sub Main()
  Dim P As Pair
  Pairs()(1) = P
End Sub
