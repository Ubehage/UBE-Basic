Function Twice(ByVal X As Long) As Long
  Twice = X * 2
End Function
Sub P(Optional A As Variant = Twice(2))
End Sub
Sub Main()
  P
End Sub
