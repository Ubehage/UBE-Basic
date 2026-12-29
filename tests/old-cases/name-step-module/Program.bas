' Step as a module's variable and as a constant (0.0.177), as VB6 takes it.
Option Explicit

Dim Step As Long

Sub Main()
  Console.Show
  Step = 5
  Console.WriteLine "1 " & Step
  Constant
End Sub

Sub Constant()
  Const Step As Long = 6
  Console.WriteLine "2 " & Step
End Sub
