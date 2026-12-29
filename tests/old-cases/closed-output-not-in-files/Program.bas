'Opens two files and writes a line to each, writes a line to the console, then ends with an error no handler takes.
Option Console
Option Explicit

Sub Main()
  Console.Show
  Open "first.txt" For Output As #1
  Open "second.txt" For Output As #2
  Print #1, "first"
  Print #2, "second"
  Console.WriteLine "console"
  Err.Raise 5
End Sub
