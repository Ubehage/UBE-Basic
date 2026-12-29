Private Type Pair
  A As Long
  B As Long
End Type

Sub Main()
  Dim P As LongPtr
  P = AddressOf X
End Sub

Private Function X() As Pair
End Function
