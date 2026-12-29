Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#If 1 Then
  Console.WriteLine "first 1"
#ElseIf 2 Then
#ElseIf garbage
#End If
#If 1 Then
  Console.WriteLine "first 2"
#ElseIf 2 Then
#Else garbage
#End If
#If 1 Then
  Console.WriteLine "first 3"
#ElseIf 2 Then
#ElseIf 1 + Then
#End If
#If 1 Then
  Console.WriteLine "first 4"
#ElseIf 2 Then
#ElseIf 3 Then x
#End If
#If 1 Then
  Console.WriteLine "first 5"
#ElseIf 2 Then
#ElseIf
#End If
#If 1 Then
  Console.WriteLine "first 6"
#ElseIf 2 Then
#ElseIf (1 Then
#End If
#If 0 Then
#ElseIf garbage
  Console.WriteLine "in 7"
#End If
#If 0 Then
#Else garbage
  Console.WriteLine "in 8"
#End If
  Console.WriteLine "done"
End Sub
