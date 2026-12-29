Type TA
  B As Byte
  L As Long
End Type
Type TN
  A As TA
  B As Byte
End Type
Function Make(ByVal V As Long) As TA
  Make.L = V
End Function
Function MakeN(ByVal V As Long) As TN
  MakeN.A.L = V
  MakeN.B = 2
End Function
Function Main() As Long
  Main = Make(7).L + MakeN(8).A.L + MakeN(0).B
End Function
