Option Explicit
Sub Main()
  Dim X As Long
  Console.Show
  X = 2
  GoTo L
  Console.WriteLine 0
[L]: Console.WriteLine 1
  GoTo [M]
  Console.WriteLine 0
M: Console.WriteLine [X]&"a"
  On Error GoTo [Handler]
  Err.Raise 5
  Exit Sub
Handler:
  Console.WriteLine "handled " & Err.Number
End Sub
