' A Function named Step (0.0.177), called with and without (), as VB6 takes it.
Option Explicit

Sub Main()
  Console.Show
  Console.WriteLine "1 " & Step()
  Console.WriteLine "2 " & Step
End Sub

Function Step() As Long
  Step = 11
End Function
