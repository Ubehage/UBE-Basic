Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#If 1 Then
  Console.WriteLine "first"
#ElseIf 1E999 Then
  Console.WriteLine "second"
#End If
  Console.WriteLine "done"
End Sub
