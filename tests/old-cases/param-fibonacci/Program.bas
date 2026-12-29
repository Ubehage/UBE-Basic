Function Fib(ByVal N As Long) As Long
  If N < 2 Then Fib = N Else Fib = Fib(N - 1) + Fib(N - 2)
End Function
Function Main() As Long
  Main = Fib(10)
End Function
