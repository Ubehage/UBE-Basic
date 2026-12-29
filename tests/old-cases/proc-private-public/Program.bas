Private Function A() As Long
  A = 5
End Function
Public Function B() As Long
  B = 7
End Function
Private Sub S()
End Sub
Public Function Main() As Long
  S
  Main = A + B
End Function
