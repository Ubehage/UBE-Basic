Function Fact(ByVal N As Long) As Long
  If N <= 1 Then Fact = 1 Else Fact = N * Fact(N - 1)
End Function
Function Main() As Long
  Main = Fact(10) Mod 1000
End Function
