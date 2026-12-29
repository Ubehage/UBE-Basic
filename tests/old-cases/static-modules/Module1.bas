Attribute VB_Name = "Module1"
Option Explicit
Sub Keep()
  Static N As Long
  N = N + 10
  Console.WriteLine "Module1 " & N
End Sub
Sub Main()
  Console.Show
  Module2.Keep
  Keep
  Module2.Keep
  Keep
  Console.WriteLine "Twice " & Module2.Twice() & " " & Module2.Twice()
End Sub
