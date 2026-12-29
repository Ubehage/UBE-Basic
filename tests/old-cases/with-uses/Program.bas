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
Sub Bump(V As Long)
  V = V + 1
End Sub
Function Main() As Long
  Dim X As TA, Y As TA, N As TN
  X.L = 3
  With N
    .A = X
    Bump .A.L
    Y = .A
    Main = Y.L * 100 + Len(.A.L) * 10 + Len(.A)
  End With
End Function
