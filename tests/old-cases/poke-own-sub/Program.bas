Dim M As Long
Sub PokeLong(ByVal A As LongPtr, ByVal V As Long)
  M = V + 1
End Sub
Function Main() As Long
  PokeLong 0, 4
  Main = M
End Function
