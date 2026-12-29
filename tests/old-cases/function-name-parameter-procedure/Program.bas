Sub T()
End Sub
Function S(ByVal T As Long) As Long
  T = T + 1
  S = T
End Function
Function Main() As Long
  Main = S(4)
End Function
