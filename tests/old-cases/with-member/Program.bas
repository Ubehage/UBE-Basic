Type TA
  B As Byte
  L As Long
End Type
Type TN
  A As TA
  B As Byte
End Type
Dim Calls As Long
Function Make(ByVal V As Long) As TA
  Calls = Calls + 1
  Make.L = V
End Function
Function Main() As Long
  Dim N As TN
  N.A.L = 41
  With N.A
    .L = .L + 1
  End With
  Main = N.A.L
End Function
