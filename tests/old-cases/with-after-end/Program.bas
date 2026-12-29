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
  Dim X As TA, Passes As Long
  With X
Back:
    Passes = Passes + 1
    .L = Passes
  End With
  If Passes < 2 Then GoTo Back
  Main = X.L * 100 + Err
End Function
