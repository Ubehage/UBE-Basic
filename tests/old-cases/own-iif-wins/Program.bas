Function IIf(ByVal A As Long, ByVal B As Long) As Long
  IIf = A + B
End Function

Function Main() As Long
  Main = IIf(40, 2)
End Function
