Option Explicit

Sub Main()
  Console.Show
  Dim X As String, S As String
  X = "abcdef": Mid$(X, "2") = "ZZ": Console.WriteLine X
  X = "abcdef": S = "1": Mid$(X, "2", S) = "YY": Console.WriteLine X
  Mid(X, " 4 ", "&H1") = "Q": Console.WriteLine X
  On Error Resume Next
  X = "abc": Mid$(X, 2, "x") = "Z": Console.WriteLine X & " error " & Err.Number: Err.Clear
  X = "abc": Mid$(X, "q") = "Z": Console.WriteLine X & " error " & Err.Number: Err.Clear
  Err.Number = "5": Console.WriteLine "Err.Number " & Err.Number: Err.Clear
  Err.Number = "abc": Console.WriteLine "Err.Number abc " & Err.Number: Err.Clear
  Err.Raise "7": Console.WriteLine "Err.Raise " & Err.Number: Err.Clear
  Err.Raise "x": Console.WriteLine "Err.Raise x " & Err.Number: Err.Clear
  Err = "9": Console.WriteLine "Err " & Err.Number: Err.Clear
End Sub
