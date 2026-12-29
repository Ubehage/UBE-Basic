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
  With X: .L = 3: End With
  If True Then With X: .L = .L + 4: End With
  Main = X.L
End Function
