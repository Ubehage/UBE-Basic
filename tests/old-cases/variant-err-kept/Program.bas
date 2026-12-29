' Reading a Variant and working out a Variant operation leave Err as it is (0.0.97): the library's routines
' use On Error, which clears Err, so the compiler keeps the program's Err around them (VB6 leaves it).
Option Explicit
Sub Main()
  On Error Resume Next
  Console.Show
  Dim L As Long
  Dim V
  Dim R
  L = 1 \ L
  V = 5
  L = V
  Console.WriteLine "after a read: " & Err.Number
  R = V + 1
  Console.WriteLine "after an operation: " & Err.Number & " " & R
  Console.WriteLine "in one statement: " & V & " " & Err.Number
  Err.Clear
  V = "x"
  L = V
  Console.WriteLine "a failed read: " & Err.Number
End Sub
