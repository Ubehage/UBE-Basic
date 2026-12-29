Sub Main()
  Dim K As Kid
  Dim N As Long
  Set K = New Kid
  With K
10  N = N + 1
    .Name = "x" & N
  End With
  If N < 3 Then GoTo 10
End Sub
