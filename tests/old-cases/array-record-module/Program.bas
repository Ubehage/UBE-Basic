Type TA
  B As Byte
  L As Long
End Type
Dim G(3) As TA
Sub Add()
  G(3).L = G(3).L + 4
End Sub
Function Main() As Long
  Add
  Add
  Main = G(3).L
End Function
