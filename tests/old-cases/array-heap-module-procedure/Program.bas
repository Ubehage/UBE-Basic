Dim G(100000) As Long
Sub Fill()
  Dim A(100000) As Long
  A(7) = 7
  G(7) = A(7) + 1
End Sub
Function Main() As Long
  Fill
  Main = G(7)
End Function
