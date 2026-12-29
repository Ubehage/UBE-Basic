Type TA
  B As Byte
  L As Long
End Type
Dim Calls As Long
Function Make(ByVal V As Long) As TA
  Calls = Calls + 1
  Make.L = V
End Function
Function Make0() As TA
  Calls = Calls + 100
End Function
Function Main() As Long
  Main = Len(Make(7)) + LenB(Make(8)) + Len(Make0) + Len(Make(9).L) + Calls * 1000
End Function
