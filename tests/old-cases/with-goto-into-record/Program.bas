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
  Dim X As TA, V As Long, E As Long
  X.L = 5
  GoTo In1
  With X
In1:
    V = 7
    V = .L
    E = Err
  End With
  Main = V * 1000 + E
End Function
