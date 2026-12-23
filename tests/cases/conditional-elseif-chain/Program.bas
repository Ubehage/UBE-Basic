Attribute VB_Name = "Program"
Option Explicit
#Const A = 1
Sub Main()
  Console.Show
#If A Then
  Console.WriteLine "one"
#ElseIf A = 1 Then
  Console.WriteLine "two"
#Else
  Console.WriteLine "three"
#End If
#If 0 Then
#ElseIf 0 Then
#ElseIf 1 Then
  Console.WriteLine "third branch"
#ElseIf 1 Then
  Console.WriteLine "fourth"
#End If
End Sub
