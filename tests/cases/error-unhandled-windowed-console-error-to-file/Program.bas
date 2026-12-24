'A windowed program (no Console=Yes) with no standard output whose standard error goes to a file opens a console window
'and writes to it, then ends with an error no handler takes: the line goes to that file.
Option Explicit

Sub Main()
  Console.Show
  Console.WriteLine "in the window"
  Err.Raise 5
End Sub
