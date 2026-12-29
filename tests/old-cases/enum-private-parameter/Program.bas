Private Enum PE
  A = 3
End Enum

Public Function P(ByVal X As PE) As PE
  P = X * 2
End Function

Function Main() As Long
  Main = P(A)
End Function
