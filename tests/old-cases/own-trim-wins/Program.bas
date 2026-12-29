' A program's own procedure named Trim is used instead of UBE's (0.0.107), as in VB6.
Option Explicit
Private Function Trim(ByVal S As String) As String
  Trim = "own Trim of [" & S & "]"
End Function

Sub Main()
  Console.Show
  Dim Kept As Long
  Kept = 7
  Console.WriteLine Trim(" x ")
  Console.WriteLine "Space is " & Kept & ", UCase$ " & UCase$("y")
End Sub
