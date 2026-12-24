Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#If 1 Then
  Console.WriteLine "first"
#ElseIf 99999999999999999999999999999999999999999999999 Then
#ElseIf 170141183460469231731687303715884105728 Then
  Console.WriteLine "second"
#End If
  Console.WriteLine "done"
End Sub
