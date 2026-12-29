Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#If 0 Then
#If 1 / 0 Then
#If 1 Then
  Console.WriteLine "never 1"
#ElseIf 1 / 0 Then
#Else
#If "x" * 1 Then
#End If
#End If
#Else
#If Foo(2) Then
#Else
#End If
#End If
  Console.WriteLine "never 2"
#ElseIf 1 Then
  Console.WriteLine "elseif"
#If 0 Then
#ElseIf 3 Then
  Console.WriteLine "inner elseif"
#ElseIf Nothing Then
#ElseIf 1 / 0 Then
#End If
#ElseIf 1 / 0 Then
  Console.WriteLine "never 3"
#Else
  Console.WriteLine "never 4"
#End If
  Console.WriteLine "done"
End Sub
