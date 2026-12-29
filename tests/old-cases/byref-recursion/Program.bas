Sub Down(N As Long)
  N = N + 1
  If N < 100000 Then Down N
End Sub
Function Main() As Long
  Dim N As Long
  Down N
  Main = N Mod 1000 + 1
End Function
