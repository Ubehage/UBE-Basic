'An error in a Sub with no handler leaves it at once and reaches the caller's On Error GoTo (VB6).
Private Steps As Long

Private Sub Work()
  Dim B As Byte
  Steps = 1
  B = 200
  B = B + B
  Steps = 2
End Sub

Function Main() As Long
  On Error GoTo Caught
  Work
  Main = 50
  Exit Function
Caught:
  Main = (Steps * 100) + Err.Number
End Function
