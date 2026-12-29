Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#If 1 Then
  Console.WriteLine "first"
#ElseIf #99/99/9999# Then
  Console.WriteLine "second"
#End If
  Console.WriteLine "done"
End Sub
