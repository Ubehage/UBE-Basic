Attribute VB_Name = "Program"
Option Explicit
#If Win64 Then
#Const P = 8
#ElseIf Linux Then
#Const P = 4
#Else
#Const P = 2
#End If
#If 0 Then
#Const A = 1
#End If
#Const A = 2
#If 0 Then
#ElseIf 1 Then
#Const R = "elseif"
#Else
#Const R = "else"
#End If
Sub Main()
  Console.Show
#If P = 8 Then
  Console.WriteLine "P = 8"
#ElseIf P = 4 Then
  Console.WriteLine "P = 4"
#Else
  Console.WriteLine "P = other"
#End If
#If A = 2 Then
  Console.WriteLine "A = 2"
#End If
#If R = "elseif" Then
  Console.WriteLine "R = elseif"
#End If
End Sub
