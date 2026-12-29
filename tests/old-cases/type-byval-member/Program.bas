Type TA
  L As Long
End Type
Sub Change(ByVal L As Long)
  L = 99
End Sub
Function Main() As Long
  Dim X As TA
  X.L = 5
  Change X.L
  Main = X.L
End Function
