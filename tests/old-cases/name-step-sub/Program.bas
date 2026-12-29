' A Sub named Step (0.0.177), called as a statement and with Call, as VB6 takes it.
Option Explicit

Sub Main()
  Console.Show
  Step
  Call Step
End Sub

Sub Step()
  Console.WriteLine "step"
End Sub
