Attribute VB_Name = "Program"
Option Explicit

'Text as Peek's and Poke's address and Poke's value: read as numbers where they stand.
Sub Main()
  Dim N As Long, B As Byte, A As String
  Console.Show
  On Error Resume Next
  A = CStr(VarPtr(N))
  PokeLong A, "42"
  Console.WriteLine N & " " & PeekLong(A) & " " & Err.Number
  PokeByte VarPtr(B), "300"
  Console.WriteLine B & " " & Err.Number
  Err.Clear
  PokeByte VarPtr(B), "2.5"
  Console.WriteLine B & " " & Err.Number
  PokeLong VarPtr(N), "x"
  Console.WriteLine N & " " & Err.Number
End Sub
