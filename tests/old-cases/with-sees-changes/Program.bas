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
  Dim X As TA, Y As TA
  With X
    X.L = 5
    Main = .L
    Y.L = 20
    X = Y
    Main = Main + .L
  End With
End Function
