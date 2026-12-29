Attribute VB_Name = "Mod2"
Option Explicit
#Const C = 3
Public Sub Show2()
#If A = 1 Then
  Console.WriteLine "Mod2 A 1"
#ElseIf A = 5 Then
  Console.WriteLine "Mod2 A 5"
#End If
#If C = 3 Then
  Console.WriteLine "Mod2 C 3"
#End If
End Sub
