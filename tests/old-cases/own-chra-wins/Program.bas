' A program's own procedure named ChrA is used instead of UBE's (0.0.136).
Option Explicit
Private Function ChrA(ByVal N As Long) As String
  ChrA = "own ChrA of " & N
End Function

Sub Main()
  Console.Show
  Dim Kept As Long
  Kept = 7
  Console.WriteLine ChrA(65)
  Console.WriteLine "AscA is " & Kept & ", Chr " & Chr(66) & ", Asc " & Asc("C")
End Sub
