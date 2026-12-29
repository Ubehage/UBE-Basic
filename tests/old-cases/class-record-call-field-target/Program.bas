'A field of the object in a Function's record given a value, with and without parentheses (MakeP().First.Name =
'"a", MakeP.First.Name = "b"), and a member of that record (MakeP().L = 4): the Function is called, the field set; the
'records end with Main, and their objects with them (VB6's output, measured 2026-12-18).
Option Explicit
Type TA
  B As Byte
  L As Long
End Type
Type TP
  First As Kid
  L As Long
End Type
Dim Calls As Long
Function MakeR() As TA
  Calls = Calls + 1
  MakeR.L = 7
End Function
Function MakeP() As TP
  Calls = Calls + 10
  Set MakeP.First = New Kid
  MakeP.First.Name = "kid"
  MakeP.L = 5
End Function
Sub Main()
  Console.Show
  MakeP().First.Name = "a"
  Console.WriteLine "1 " & Calls
  MakeP.First.Name = "b"
  Console.WriteLine "2 " & Calls
  MakeP().L = 4
  Console.WriteLine "3 " & Calls
End Sub
