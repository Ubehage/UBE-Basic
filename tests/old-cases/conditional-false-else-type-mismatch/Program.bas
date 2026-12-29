Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#If 1 Then
  Console.WriteLine "a"
#Else
#Const Q = "a" * 2
#End If
End Sub
