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
  Dim N As TN, X As TA
  With N
    With X
      .L = 30
    End With
    .B = 2
  End With
  Main = X.L + N.B + N.A.L
End Function
