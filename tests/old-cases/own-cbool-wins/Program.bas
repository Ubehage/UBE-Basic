' A program's own Function named CBool is used instead of UBE's (0.0.138).
Option Explicit
Private Function CBool(ByVal N As Long) As String
  CBool = "own CBool of " & N
End Function

Sub Main()
  Console.Show
  Dim Kept As Long
  Kept = 7
  Console.WriteLine CBool(0)
  Console.WriteLine "CVar is " & Kept & ", CByte " & CByte(200) & ", CLngLng " & CLngLng(-5)
End Sub
