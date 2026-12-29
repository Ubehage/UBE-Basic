' An Enum's member named Step (0.0.177), alone and with the Enum's name, as VB6 takes it.
Option Explicit

Enum Kinds
  First = 1
  Step = 12
End Enum

Sub Main()
  Console.Show
  Console.WriteLine "1 " & Step & " " & Kinds.Step
End Sub
