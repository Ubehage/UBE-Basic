'A console program started with no standard error (a service, the scheduler, a script that closed it) that ends with
'an error no handler takes: no box (it would wait for a click nobody can give), the line goes nowhere, exit code 1.
Option Console
Option Explicit

Sub Main()
  Console.Show
  Console.WriteLine "before"
  Err.Raise 5
  Console.WriteLine "after"
End Sub
