Private Type Named
  Id As Long
  Name As String
End Type

Sub Main()
  Dim P As LongPtr
  P = AddressOf X
End Sub

Private Sub X(R As Named)
End Sub
