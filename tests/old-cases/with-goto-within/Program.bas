Option Explicit
Sub Main()
  Dim K As Kid
  Dim N As Long
  Console.Show
  Set K = New Kid
  With K
    .Name = "a"
10  N = N + 1
    .Name = .Name & N
    If N < 3 Then GoTo 10
    If N = 3 Then GoTo Done
    .Name = "never"
  End With
Done:
  Console.WriteLine K.Name & " " & N
  With K
    With New Kid
      .Name = "inner"
      If N = 3 Then GoTo Outer
      .Name = "never"
    End With
Outer:
    .Name = .Name & "!"
  End With
  Console.WriteLine K.Name
End Sub
