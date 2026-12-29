'A member of a Function's record without parentheses, where the record holds an object (MakeP.First.Name,
'MakeP.First.Twice(2)), and with the module's name in front (Program.MakeR.L) (VB6, measured 2026-12-18).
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
  Console.WriteLine "a " & MakeP.First.Name & " " & Calls
  Console.WriteLine "b " & MakeP.First.Twice(4) & " " & Calls
  Console.WriteLine "c " & MakeP.L & " " & Calls
  Console.WriteLine "d " & Program.MakeR.L & " " & Calls
  Console.WriteLine "e " & (MakeP.First Is Nothing) & " " & Calls
End Sub
