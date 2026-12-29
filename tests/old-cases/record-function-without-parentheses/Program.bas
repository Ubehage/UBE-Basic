Type TA
  B As Byte
  L As Long
End Type
Function Make() As TA
  Make.L = 40
End Function
Function Main() As Long
  Dim Y As TA
  Y = Make
  Main = Y.L + Make().L + 2
End Function
