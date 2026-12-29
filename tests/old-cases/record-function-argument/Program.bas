Type TA
  B As Byte
  L As Long
End Type
Function Make(ByVal V As Long) As TA
  Make.L = V
End Function
Sub Show(T As TA, ByRef Seen As Long)
  Seen = T.L
  T.L = 0
End Sub
Function Main() As Long
  Dim Seen As Long
  Show Make(9), Seen
  Main = Seen
End Function
