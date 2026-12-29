Sub SetIt(A As Long)
  PokeLong VarPtr(A), 21
End Sub
Function Main() As Long
  Dim L As Long
  SetIt L
  Main = L
End Function
