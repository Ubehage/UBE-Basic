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
  With N
    With .A
      .L = 88
    End With
    .B = 4
  End With
  Main = N.A.L + N.B
End Function
