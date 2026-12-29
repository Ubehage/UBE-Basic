Option Base 1
Type TA
  L As Long
End Type
Function Main() As Long
  Dim T(2) As TA
  T(2).L = 4
  Main = LBound(T) * 10 + T(2).L
End Function
