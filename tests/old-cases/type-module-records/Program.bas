Type TA
  B As Byte
  L As Long
End Type
Dim M As TA
Private P As TA
Public G As TA
Sub SetAll()
  M.L = 11
  P.L = 12
  G.L = 13
End Sub
Function Main() As Long
  SetAll
  Main = M.L + P.L + G.L
End Function
