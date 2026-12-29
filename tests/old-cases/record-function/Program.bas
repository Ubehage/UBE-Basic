Type TA
  B As Byte
  L As Long
End Type
Function Make(ByVal V As Long) As TA
  Make.L = V
  Make.B = 3
End Function
Function Main() As Long
  Dim Y As TA
  Y = Make(42)
  Main = Y.L + Y.B
End Function
