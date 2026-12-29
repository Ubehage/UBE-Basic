Dim N As Long
Sub S()
  N = 1
  Exit Sub
  N = 2
End Sub
Function Main() As Long
  S
  Main = N
End Function
