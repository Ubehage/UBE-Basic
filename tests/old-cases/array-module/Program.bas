Dim G(3) As Long
Sub Add()
  G(3) = G(3) + 4
End Sub
Function Main() As Long
  Add
  Add
  Main = G(3) + UBound(G)
End Function
