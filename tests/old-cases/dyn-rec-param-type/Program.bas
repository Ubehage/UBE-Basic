Type TA
  L As Long
End Type
Type TB
  L As Long
End Type
Sub F(P() As TA)
End Sub
Function Main() As Long
  Dim B() As TB
  F B
End Function
