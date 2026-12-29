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
  Dim X As TA
  With X
Again:
    .L = .L + 1
    If .L < 42 Then GoTo Again
    Main = .L
  End With
End Function
