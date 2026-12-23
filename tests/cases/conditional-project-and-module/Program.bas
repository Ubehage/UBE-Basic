Attribute VB_Name = "Program"
Option Explicit
#Const A = 5
Sub Main()
  Console.Show
#If A = 5 Then
  Console.WriteLine "Program A 5"
#ElseIf A = 1 Then
  Console.WriteLine "Program A 1"
#End If
#If B = 2 Then
  Console.WriteLine "Program B 2"
#End If
#If C = 0 Then
  Console.WriteLine "Program C unseen"
#End If
  Mod2.Show2
End Sub
