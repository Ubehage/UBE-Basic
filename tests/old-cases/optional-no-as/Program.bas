Sub P(Optional A = 5)
  Console.WriteLine VarType(A) & " " & A
End Sub
Sub Main()
  Console.Show
  P
  P "x"
End Sub
